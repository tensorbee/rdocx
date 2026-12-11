# F-X308, all aspects, pass 1

**Reviewed**: the uncommitted F-X308 work in worker
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x308-claude`, branch
`work/f-x308-claude`, Base `983d8b4e`. That is 24 tracked files, 1,389
insertions and 248 deletions, plus 32 new `crates/oxml-layout/fonts/*.ttf.zlib`
assets. The live `git diff` hashes to sha256 `92173980f374c4f4`, equal to the
frozen `F-X308-tracked.diff`. Each of the 32 untracked assets has the git blob
id that `F-X308-full-binary.patch` (sha256 `f669469e`) records for it. Paths
below are relative to the worker root unless they name the canonical plan.

**Contract read**: `.claude/plans/F-X308-design.md` (584 lines), its 15
`.claude/reviews/F-X308-*` reviews, Q-S961-10, -11 and -12 in
`docs/sprints/CURRENT_SPRINT.md:155-157`, the F-X286 "S96.1 F300/F308
BundledFontSources composition amendment" (`.claude/plans/F-X286-design.md:540`),
the F-X300 "Selected F308 composition" section and its local provider
checkpoint, and `.claude/commands/verify.md` step 10.

**Verdict**: 1 defect, 2 smells, 9 nitpicks

## Defects

### D1, existing test carriers call the newly gated APIs without the gate, so the reduced configurations no longer compile them
`crates/rpptx/tests/integration.rs:1205`
`crates/rdocx/tests/integration_test.rs:774`
`crates/rdocx/src/document.rs:79113`

The plan requires that "Changed Native modules and existing carriers require
real no-default/all-features compilation" (`.claude/plans/F-X308-design.md:506`)
and that test-only references be cfg-gated rather than lean on an all-target
graph (`.claude/plans/F-X308-design.md:494`).

The diff moves `Presentation::from_html` behind `html-import`
(`crates/rpptx/src/html.rs:1718`). Eight `rpptx` integration tests, or their
helpers, are still gated on `default-template` and call it:
`integration.rs:1205` (call at 1208), 1837 (call at 1913), 36932 (call at
36938), 37104 (37107), 37137 (37142), 37199 (37201) and 37225 (37234). That file
deliberately keeps feature-subset compilability, with 28 `render` gates and
these `default-template` gates. Under
`cargo test -p rpptx --no-default-features --features default-template`, which
is the exact feature set `rpptx-wasm` selects, every one of those calls names a
method that does not exist.

On the Word side the 29 backend methods are now `#[cfg(feature = "render")]`
(for example `crates/rdocx/src/document.rs:54473`) and `insert_html_fragment` is
behind `html-import` (`document.rs:40108`). The unit-test module that starts at
`document.rs:58083`, which already carries 13 `system-fonts` gates, calls
`insert_html_fragment` at 79113 and 79130 and `to_pdf` at 80451 with no feature
gate, and `crates/rdocx/tests/integration_test.rs` calls `to_pdf_deterministic`
ungated from line 774 onward. So `cargo test -p rdocx --no-default-features`
cannot compile either.

The evidence never compiled these carriers. RUNS 013 to 016 are `--lib` checks
only. Whether Base compiled `rdocx` tests under `--no-default-features` is not
established here. Either way the configuration the plan names is uncompilable
after this diff, and for `rpptx` the breakage is new, because Base gated
`from_html` and these tests on the same feature. The fix is to gate each
listed test on the feature that owns the API it calls (`html-import` or
`render`) and add the carrier compilations to the evidence. This finding comes
from reading the code. Nothing was built, to keep disk use down. The failure
is certain because each call names an item that does not exist in that
configuration.

## Smells

### S1, nothing in the repository rejects losing `toPdf` from the ordinary Word WASM package
`crates/rdocx-wasm/src/lib.rs:251`
`crates/rdocx-wasm/Cargo.toml:29`

The plan makes "Default no-export-removal" a hard gate
(`.claude/plans/F-X308-design.md:550`). Its test matrix names "Cargo feature
unification accidentally removes methods" as the wrong behaviour to reject
(`F-X308-design.md:84`). The in-repository A308-2 control
`fx308_feature_consumers_have_exact_surface` (`crates/rdocx/tests/integration_test.rs:44643`)
exercises Native only. The existing Node test, which used to fail if `toPdf`
broke, is now `#[cfg(all(target_arch = "wasm32", feature = "render"))]`, so it
compiles out silently when `render` leaves the default. Mutant M12
(`default = []`) survived `cargo check --tests`. Only the custody script M12b,
which parses generated `.d.ts`, caught it. The CI WASM job
(`.github/workflows/ci.yml:613-664`) checks package files and a bare import,
not the export list. A one-line manifest regression would publish
`@tensorbee/rdocx-wasm` without `toPdf` and CI would still pass. Add a
default-recipe guard that runs in CI, for example a default-config test that
asserts `cfg!(feature = "render")` like the Native control does, or an export
check in the existing WASM package step.

### S2, the selected private-overlay APIs have no recorded owner after this diff
`crates/oxml-layout/src/bundled_fonts.rs:528`

The plan selects "actual private-only observation/binding APIs" as F-X308
scope (`.claude/plans/F-X308-design.md:569-570`). Those are the bound fact and
its setter (`:401`), the lower state API and records (`:426-447`), the counters
(`:449-457`), the Native JSON aggregate (`:463-478`) and the one PyO3
registration (`:480`). The F-X286 amendment calls them normative "in F308"
(`.claude/plans/F-X286-design.md:569-576`). Leaving them out of the ordinary
source is correct, because the plan forbids them there (`F-X308-design.md:401`,
`:478`). But nothing transfers their implementation to the F-X286 private
overlay. The handoff exists only as writer flag 5. The omission branch also
needs the original eager static-TTF provider, and this diff deletes that
provider from ordinary source. So the overlay has to restore 32
`include_bytes!` sources and put the retention guard ahead of the
`REGISTRY.get_or_init` at `bundled_fonts.rs:531` and the base initializer at
`crates/oxml-layout/src/font.rs:4421`. Unless Root or the INT records an
explicit owner, an adopted amendment or a delivered overlay patch, F-X308
completion would mark selected scope done that nobody owns. The F-X286 final
omission and census gate would then have no implementer.

## Nitpicks

- `crates/oxml-layout/Cargo.toml:16`: writer flag 1, crate size. The published archive grows from 4,936,099 to 9,718,737 bytes, which leaves 767,023 bytes below the 10,485,760-byte limit. Keeping the original TTFs is required, not optional. The plan says "retaining all original TTF/legal/subset source" in the package (`F-X308-design.md:552`), and its own package model kept them (`:273-279`). The published crate's unit tests also `include_bytes!` the TTFs (`crates/oxml-layout/src/bundled_fonts.rs:903`, `:942`, `crates/oxml-layout/src/font.rs:5943`). The headroom is neither a defect nor a smell. `ci.yml:932-935` and verify step 10 both fail loudly before any oversized publication. HLD 15 should still record the measured archive size and remaining headroom at `docs/hld/15-build-and-toolchain.md:1500`, so the next font addition is designed against it.
- `docs/hld/15-build-and-toolchain.md:449`: the edited paragraph still says "all 27 TTFs". The CI list and `scripts/test_sprint_workflow.py:2514` both require 32.
- `.github/workflows/ci.yml:894`: writer flag 2. The new `.ttf.zlib` inventory step follows directly from `F-X308-design.md:552` ("Font asset package include must add the actual32 encoded suffix files") and sits in an existing job, so it is inside the contract. `assert_ci_oxml_layout_package_inventory` (`scripts/test_sprint_workflow.py:2488`) does not pin it, so a later edit could drop it silently.
- `crates/rdocx-cli/Cargo.toml:43`: writer flag 3, M11 is an equivalent mutant, not a test gap. The CLI calls none of the 29 gated methods. It renders through `oxml_pdf` directly (`crates/rdocx-cli/src/commands.rs:888`, `:939`, `:2365`, `:2504`). So `render` is redundant there, although the plan asks for it (`F-X308-design.md:504`). M11b and M11c show that the import and Python edges are load-bearing.
- `crates/rpptx/Cargo.toml:25`: writer flag 4. The 285-byte `rpptx-wasm` growth can be attributed and was not. On wasm32, `cargo tree -e normal,features` shows `scraper` and its graph leaving `rpptx-wasm` (cssparser, html5ever, selectors, string_cache, parking_lot and others). `stable_deref_trait` and `rustc-hash` lose their `std` feature, and `miniz_oxide` 0.9.1 enters. The shared crates therefore build with different features and different code. No size saving is claimed, so the delta needs a line in the evidence, not a fix.
- `crates/oxml-layout/src/font.rs:4868`: the cold-child directory under `temp_dir` is kept even when the child succeeds, and `create_dir` refuses to retry. A reused PID meeting a leftover directory fails the test spuriously. This copies the existing F-X300 pattern at `font.rs:4602`, so it matches local convention.
- `crates/oxml-layout/src/bundled_fonts.rs:504`: the comment says the decoder test runs "on every tested target". That test runs only on hosts that run `cargo test`. The wasm32 coverage is the design probe `f-x308/fixed-font-wasm-probe-2`, which used the same 32 encoded assets (ASSET_EQUALITY `manifest_encoded_match` on all 32), the same flags and `miniz_oxide` 0.9.1 with the same `default`/`with-alloc` features. `docs/hld/15-build-and-toolchain.md:1509` repeats the claim. Writer flag 7 correctly leaves the shipping-build wasm decode for the final gate.
- `crates/rdocx-wasm/Cargo.toml:26`: `docs/hld/10-bindings-spec.md:4334-4336` places the reduced artifact in a distinct `rdocx-wasm-core` output directory, and the plan adds a variant-labelled manifest (`F-X308-design.md:514`). No checked-in recipe produces either, and run 204 copied the reduced wasm to `artifacts/204-new-wasm-rdocx-reduced/` without one. The plan's runtime export comparison (`F-X308-design.md:550`) is also missing, because `wasm_inventory.sh` parses `.d.ts` only. Both belong in the declared final debt next to writer flag 7.
- `crates/oxml-layout/src/font.rs:4900`: evidence currency. The only recorded fmt run, 023, failed at diff `9d64b34a` and was never rerun. I ran `cargo fmt --all --check` (toolchain 1.97.1) at diff `92173980`, and it exited 0 with the tree unchanged. GREEN for the four `oxml-layout` fx308 tests was recorded at diff `814b23f3` (runs 010 and 011). At the final source it shows only through sibling passes in the mutant logs: M08 passes the builtins, decoder and inventory tests, and M01 and M07 pass the segmenter test. Rerun them once at the final diff before completion.

## Writer flags, judged

1. Crate size: required by the plan and by the published crate's own tests, under the limit and gated. Nitpick only.
2. CI step: inside the contract. Nitpick for the missing workflow-test pin.
3. M11 and M12: M11 is equivalent. M12 exposes S1.
4. rpptx-wasm +285 bytes: explained by the feature-graph change. Nitpick.
5. Private overlay pieces: S2.
6. Allocator: acceptable. `OFFLINE_ALLOCATOR_EVIDENCE.txt` records that `mimalloc` is absent from the lock, the registry source and the cache. Adding the dependency would change the lock without network. The plan allows an unavailable outcome with the ordinary allocator kept (`F-X308-design.md:536`, `:574-576`), and HLD 15 keeps it as an evidence-conditioned study with no hidden flag.
7. Final-gate debt: acceptable as final debt. See the nitpicks at `bundled_fonts.rs:504` and `rdocx-wasm/Cargo.toml:26`.

## Not found

- **correctness, decoder.** `decode_fixed` (`bundled_fonts.rs:481`) uses a fresh `DecompressorOxide`, a zero-initialized output of exactly `decoded_len`, output position 0, `TINFL_FLAG_PARSE_ZLIB_HEADER` with Adler-32 checking left on, and the non-wrapping flag. It accepts only `Done` with full input consumption and the exact produced length. The test refuses checksum, truncation, trailing-byte, short-output and long-output variants for all 32 assets, and M02 and M03 are RED. The `expect` at `bundled_fonts.rs:508` is unreachable on the admitted host and wasm32 paths, as the plan's hard promotion gate requires.
- **correctness, lazy ownership and identity.** The registry builds one typed and one erased edge per allocation (`bundled_fonts.rs:531-545`). Registration uses `push_face_info` with no payload request. `registered_bundled_ordinal` reads `REGISTRY.get()` only and matches by `Arc::ptr_eq`. `bundled_font_source` returns `None` for an out-of-range ordinal before the registry exists. `font_data_for_face` keeps the ID hit, the same-source scan, the lazy built-in branch and the old copy fallback in that order (`font.rs:4431-4462`). In the composed F-X300 build the raw selected-owner table is gone and the base stores only the Database (`font.rs:4417`), as `F-X300-design.md` "Selected F308 composition" requires. The cold-child control covers caller-only noninitialization, the invalid ordinal, all metadata fields and the generic families against the real parse, zero requests at construction, first and repeat selection, the second manager, the helper, the output edge, `Debug`, all 32 from the public API with borrowed slices, and an independent caller overlay. Mutants M01, M04, M05, M06 and M07 are RED.
- **contract, feature gating.** Exactly the 29 FEATURE_SURFACE backend methods are gated. The `html` module, its re-exports, `insert_html_fragment` and its four private helpers are gated. `oxml-pdf` stays mandatory. `rpptx` `html-import` enables `default-template` and owns `scraper`. Default feature lists equal the old effective surfaces. All three `rdocx` dependants name their features. Lib checks pass with no defaults and with `default-template` only. The WASM `.d.ts` inventories match for ordinary Word (14 methods), reduced Word (13), ordinary PPT (5) and PPT render (6). The wheel smoke confirms import, PDF, PNG and Markdown, plus a Python exception for a missing file.
- **contract, profiles.** `release-cli` changes only `panic` and `wasm-size` changes only `opt-level`. Both are custom profiles that no existing recipe selects. Neither pyproject names a profile. `release` is unchanged. CLI receipts give identical exits, stderr and output bytes for base `release`, new `release` and new `release-cli` across text, PDF, PNG and four user-error cases. M10 is RED.
- **contract, segmenter.** `new_lstm` replaces `new_auto` at `font.rs:4325`. icu_segmenter 2.3.0 `new_auto` uses the same LSTM models for Thai, Lao, Khmer and Burmese and adds dictionaries only for Chinese and Japanese, and the filter keeps only boundaries with ComplexContext on both sides. The control asserts that production equals the old automatic effective vector on the plan's sample categories, and M08 and M09 are RED. Both production wrappers (`font.rs:3359`, `:3476`) consume only this set, so function equality covers their layout. The hash harness has no Southeast Asian sample, so no extra render-byte credit is claimed.
- **ooxml.** No XML reader or writer changed.
- **panics.** No new indexing, slicing or arithmetic on untrusted input. The new indexing is over the fixed 32-row table, after a bounds check or inside `from_fn`.
- **structure.** No new trait, generic, crate, module or file other than the Q-S961-12 assets. `LazyBuiltinSource` does real decode and owner work, so it is not a forwarding wrapper. The test hooks follow the file's existing `cfg(test)` counter convention.
- **licence custody.** ASSET_EQUALITY reports all 32 originals unchanged from Base, all 14 licence, notice and subset files byte-equal, and every encoded asset equal to the reviewed candidate manifest `8663ae7a`.
- **output equality.** `hash_harness: 49 entries match` at the final diff (run 211), and the Base run (105) matches as well. The harness hashes each sample's deterministic PDF bytes, so the seven golden pixel buffers rasterized from those PDFs cannot move. `rdocx` integration ran in full at the final diff with 588 passed (run 218).
- **prose.** `python3 scripts/prose_check.py` reports 0 violations on the five changed HLD files.
