# F-X304, microscope, pass 1

**Reviewed**: the uncommitted working diff in worker `rdocx-s961-f-x304-claude`, branch `work/f-x304-claude`, Base `7f4181d8`. 17 files, +2310/-726. The live `git diff` and the frozen copy `F-X304-final.diff` both hash to `08e43a3b356d29146a2adca5504d5756e3b35ad9f69ce2e28a8e6b9b6c83ab14`, checked at the start and at the end of this pass.
**Verdict**: 0 defects, 3 smells, 6 nitpicks

Independent reviewer. I did not write this code. I changed no code and no tracked file, and I ran no build. Every runtime claim below comes from the recorded custody logs, read at the assertion and input level. The independent runs were limited to the custody `borrow_scan.py`, a separate site counter and diff normalisers, all over source text.

## Contract read

- `.claude/plans/F-X304-design.md`, sha256 `5ea8673e...13ff7`, matches `contract-pins.txt`. It has no INT section. Its amendments are the manual borrower closure and the selected whole-story implementation contract, lines 126 to 260.
- `.claude/reviews/F-X304-manual-borrow-contract-pass-1.md`, `F-X304-word-borrow-contract-pass-1.md` and `F-X304-child-drafts-pass-3.md`. Hashes match the pins.
- `.claude/scratch/S96.1-design-inputs/f-x304/child-drafts-3`, especially `OBSERVATION_CONTRACT.md` and `AC_COVERAGE.json`.
- Canonical moved from `7f4181d8` to `77e10d34` with no change under `crates/rdocx-py` or `crates/rpptx-py`. Only HLD 03 and 12 gained other stories' appended text, so integration is textual only.

## Defects

None.

## Smells

### S1, the Python threaded carriers show predecessor RED for 5 of 13 branches and check semantics only after the progress assertion
`crates/rdocx-py/tests/test_rendering_threads.py:2437`
`crates/rpptx-py/tests/test_documented_examples.py:14242`
`crates/rpptx-py/tests/test_documented_examples.py:14266`

A304-2 names the existing GIL helper with old attached RED for each named new branch. Plan line 86 asks for old-source functional success followed by absent-progress RED, and line 91 says public success and full semantic checks precede the old-source failure. The Rust libtests meet this. The Python carriers do not. Each multi-branch test calls the helper once per branch and stops at the first failure, and its semantic assertions follow every helper call. The predecessor logs `logs/red-python-2/test_rendering_threads.log`, `logs/red-python-2/test_documented_examples.log` and `logs/ppt-python-rerun-pred.log` therefore show helper RED only for Word path open, Word default, Word stream save, PPT path open and PPT `add_slide`. Word `Document.open(str)` (line 2438), stream open (2439), bytes open (2440), PPT `from_bytes` (14243), default (14244), `save`, `to_bytes` (14248), `add_slide_at` (14267) and `remove` have GREEN only. The Rust observer does give a per-branch RED and GREEN for all 13 native intervals, and `OBSERVATION_CONTRACT.md` treats the helpers as controls. So no branch is unproven. But the Python half of the A304-2 row is narrower than stated, and HLD 12 says the carriers reuse the helpers "for each new branch". The plausible wrong behaviour a later edit could hide is an installed-wheel branch that stops detaching while its sibling earlier in the same test still does. Fix by one helper call per test, or by recording each branch's progress before asserting, with semantic checks first.

### S2, A304-4's late graph input is not exercised, and native refusal identity is compared only for early failures
`crates/rdocx-py/tests/test_core.py:25628`
`crates/rdocx-py/tests/test_core.py:25581`

A304-4 lists "bad path/late graph" with the same first exception and source sentinel. The new fixtures cover a missing path and `b"not a package"`, both refused at archive entry. Both are asserted only as `pytest.raises(Exception)`, with the class printed and matched across arms in `logs/python-cross-arm.txt` (`PackageError` both times). No fixture opens a valid archive whose part graph fails later inside the now detached `rdocx::Document::from_bytes` or `open`, and no PPT native refusal class is compared across arms. The PPT Rust cases at `crates/rpptx-py/src/presentation.rs:6434` assert only `is_err()`. The detach wraps an unchanged `Result`, so the risk is low. The promised row is still not discharged by a reduced example, which the microscope contract forbids. Add one late-failing package per family and assert the exact class and message cross-arm.

### S3, interpreter admission accepts any GIL-enabled CPython 3.12 and does not refuse a mismatched build
`crates/rdocx-py/src/document.rs:23139`
`crates/rpptx-py/src/presentation.rs:6120`

`OBSERVATION_CONTRACT.md` requires the frozen `sys.version_info` and build identity, plus the interpreter library or link input matching the paired route, and says a missing or mismatched identity fails admission before a progress verdict. It also asks for the effective PyO3 configuration and artifact linkage. The implemented check admits on `sys.version_info[:2] == (3, 12)`, CPython and the GIL premise. It logs the patch and `base_prefix` but does not compare them to a frozen value. The pairing is then shown only by reading the logs. Every record in `RUNS.json` `raw_observer_records` carries the same `cpython 3.12.13` uv prefix, and `tools/env.sh` sets `PYO3_PYTHON` to that build. No effective PyO3 configuration or linkage record is in custody. The evidence happens to agree, but the gate as written cannot refuse a drifted second arm. Pass the frozen identity into admission, and retain the effective PyO3 configuration.

## Nitpicks

- `crates/rpptx-py/tests/test_documented_examples.py:14298`, `pytest.raises(Exception)` for the out-of-range `add_slide_at` and at 14307 for the stale sibling. The atomic-refusal premise is right, but the exact class is not pinned.
- `crates/rdocx-py/src/document.rs:23285`, the Word root guard control drives only the paragraph iterator. The table iterator's count refusal at `crates/rdocx-py/src/table.rs:440` is correct by inspection but unexercised, and mutant M4 targets only the paragraph form.
- `crates/rdocx-py/src/document.rs:23161` and `crates/rpptx-py/src/presentation.rs:6139`, the probe, admission, observe and progress helpers are duplicated across the two crates, about 150 lines each. Acceptable without a shared test module, recorded for awareness.
- `/Users/atulsharma/rdocx-temp-custody-20261112/s961-f304-impl-1/logs/hash-harness-applicability.txt:3`, the recorded diffstat is from `candidate-1` (828 lines in `document.rs`), not the final diff (887). The non-applicability argument still holds because the `rdocx` graph excludes both binding crates.
- `/Users/atulsharma/rdocx-temp-custody-20261112/s961-f304-impl-1/logs/clippy-1.log:1`, the clippy command and flags are not recorded. The log shows no warning, but `--all-targets` and `-D warnings` coverage of the new cfg(test) code cannot be confirmed from custody. `/verify` will settle it.
- `crates/rpptx-py/tests/test_documented_examples.py:14234`, the PPT family has no cross-arm signature or output hash record like Word's `test_fx304_io_routes_same_result` at `crates/rdocx-py/tests/test_core.py:25637`. Within-arm byte equality and the predecessor-passing held and fresh control cover most of it.

## Writer's disclosures judged

1. **Single exact binding libtests.** Accepted. `tools/rust_arm.sh` runs `--exact` per test with `--test-threads=1`, one process per observed operation, which is what the single-use observer needs.
2. **Predecessor `let` split.** Accepted. I compared every marker hunk in `predecessor-instrumentation-2.diff` with Base. Each splits one native call into a `let` with markers on either side. Call order, error mapping and publication are unchanged. The predecessor libtest bodies differ from the candidate's only by `rustfmt` layout, checked by a whitespace-insensitive diff of both test sections in both crates. The wheel build started at 01:11:02, after `predecessor-instrumentation.diff` was written at 01:10:38, so custody does not prove the export was untouched at build time. Even if it had been instrumented, the non-test build differs only by those neutral `let` splits.
3. **Discarded RED and two PPT Python fixes.** Accepted. `red-rust-1` is retained and `red-rust-2` is the counted arm. `logs/red-python-2/test_documented_examples.log` shows the held and fresh test failing on a stale `slides` handle in the test itself. The rerun logs show it passing on the predecessor while both GIL tests still fail on absent progress, and passing on the candidate.
4. **Stale binary incident.** Accepted. The failing `green-rust-final` records match the mutant behaviour exactly. `word-stream-save` shows `before=(1, 3)` like M7, and `ppt-add-slide` shows `ok:'alpha 0 0'` like M3. `green-rust-final-2` ran after a touch with fresh compiles and is 15 of 15 GREEN. The final wheels could not carry mutant code, because `cargo test --lib` builds only the test unit, not the maturin cdylib unit.
5. **Python helper coverage limits.** Accepted as disclosed, and sharpened by S1.

## Challenge results

### The 533 converted root borrows

- Independent count over the final worker source: 534 production `try_borrow` sites. Word is document 94, formatting 8, paragraph 25, run 16, table 64, which is 207. PPT is dml 24, presentation 19, shape 81, slide 92, table 54, text 57, which is 327. The extra one is the new `slides.index` guard at `crates/rpptx-py/src/slide.rs:1564`. Per-file counts equal both rosters.
- Guard kinds are preserved. Removed `borrow_mut` against added `try_borrow_mut` is 80 against 80 for Word and 100 against 100 for PPT, after discounting one test site each. Shared is 127 and 226 plus the new index guard.
- Remaining production `.borrow` sites are exactly the 33 Word and 4 PPT nonroot objects from the reviewed rosters, plus `fx297_owned_cell_decline_join_legs`, which is `#[cfg(all(test, debug_assertions))]` at `crates/rdocx-py/src/document.rs:20764`.
- A normaliser that maps `try_borrow*(..)?` back to `borrow*(..)` leaves 108 of 507 hunks. I read every one. They are the 83 return-type changes, the detach sites, the tests and `rustfmt` reflow. No production addition introduces `unwrap`, `expect`, `.ok()`, `unwrap_or` or `map_err(|_|`.
- Swallow search: the only remapping wrapper around a root-borrowing helper is `SlideCollection.index`, now guarded first at `crates/rpptx-py/src/slide.rs:1564`. Mutant M2 shows it would otherwise become `ValueError`.
- Absence, default, date and revision mapping is preserved. App `text`/`read` and Core `read` return `Ok(None)` only after a successful borrow, at `crates/rdocx-py/src/document.rs:3957` and `crates/rpptx-py/src/presentation.rs:727`. Core `text` defaults, `date` parses and `revision` trims, parses and clamps only on the successful value. Word `__getitem__` propagates `get?` before `KeyError`. `__contains__` keeps the empty-name short circuit, and M6 kills its reversal. The paragraph count keeps its first guard through the fallback at `crates/rdocx-py/src/paragraph.rs:1239`. The iterator refuses before increment, and M4 kills the reversal. `Cell.tables` and `CellParagraphCollection.item` use explicit `Some`/`None` matches, at `crates/rdocx-py/src/table.rs:2489` and `:2929`.

### The 83 return-type changes

Word has 43: 2 settings, 3 custom, the App `text` helper, 6 App text getters, 15 App scalars, Core `read` and `text`, 12 Core getters, and the paragraph and table lengths. PPT has 40: the App `read` helper, 21 App getters, Core `read` and `text`, 15 Core getters and custom `__len__`. `PyResult<T>` exposes `T` to Python, so there is no signature or stub implication. Spot checks of `_rdocx.pyi` (`author -> str`, `revision -> int`, `track_revisions -> bool | None`) match the unchanged success types. The `__init__.py` wrappers contain no `except` that could catch the new `RuntimeError`. Installed stubtest and strict mypy have not run. They are the declared final A304-1 gate and remain open.

### Detach sites

- No Python object crosses any closure. The captures are an owned `PathBuf`, `&Vec<u8>`, `&[u8]` from immutable `bytes`, `self.inner` by disjoint field capture, `&rpptx::Presentation` and `usize` values. Python extraction, `rdocx_to_pyerr`/`rpptx_to_pyerr`, `PyBytes::new`, `write.call1`, the count check, owner preparation, result allocation and publication all sit after `detach` returns, attached. See `crates/rdocx-py/src/document.rs:557`, `:13487`, `:13507`, `:13676` and `crates/rpptx-py/src/presentation.rs:985`, `:996`, `:1012`, `:1071`, `:1084`. Non-nightly `Ungil` is `Send` and would admit a `Py<T>`, so this was checked by reading each closure, not by relying on the compiler.
- Torn state cannot be observed. Word stream save runs under the generated `&mut self` guard (`crates/rdocx-py/src/document.rs:13656`). PPT save and `to_bytes` hold the generated shared guard, so concurrent readers share only `&rpptx::Presentation`, which compiles as `Sync`. There is no `unsafe impl` or `UnsafeCell` in the native crates. Constructors publish no root until success.
- The PPT mutable guard is continuous. `presentation` stays bound across `detach` with only `&presentation.inner` captured, and preparation and publication reuse the same guard (`crates/rpptx-py/src/slide.rs:1370`, `:1421`, `:1578`). M3 (drop and reborrow) is killed by the held-slide probe reading `alpha 0 0` instead of `RuntimeError`.

### Observer evidence

The markers sit inside each detached closure, immediately around the native call or the clone and edit. The worker spins without the GIL until the armed invocation is Inside. It records that state, then attaches and records state before and after real Python work (`sum(range(5000))`), plus a held-child call where a root is live. Under the admitted GIL-enabled build, completed attached work with Inside on both sides proves the GIL was released during that native interval. All 13 candidate records in `green-rust-final-2` show `requested`, `before` and `after` equal to `(1, 2)` and final `(1, 3)`. All 13 predecessor records in `red-rust-2` show `requested=(1, 2)` with `before` and `after` at `(1, 3)`, failing only at the progress assertion after the semantic checks passed. The join runs detached and is never credited. Shared-guard cases show a read succeeding and a write refused with `Already borrowed`, and mutable cases show `Already mutably borrowed`. Both fixed default factories yielded qualifying overlap in every recorded run.

### Mutants

Seven planned and eight runs. The first M3 did not compile (E0382) and is correctly not credited. The second M3 compiled and was killed. Every credited kill is a semantic assertion, never a compile failure. M1 is `PanicException` against `RuntimeError`, M2 is `ValueError` against `RuntimeError`, M4 is `gamma` against `beta`, M5 is `ok:None` against `RuntimeError`, M6 is `RuntimeError` against `ok:False`, M7 is a progress record at `(1, 3)`, and M3 is a held read succeeding. Each records the fixed, mutated and restored sha256, and every restore matches.

### Acceptance rows

- A304-1. Word routes, output sha and `__text_signature__` match across arms, and defaults and None agree. The PPT leg is within-arm only (nitpick). Installed typing and stubs are final.
- A304-2. All 13 branches have a native-interval RED and GREEN. The Python helper half is partial (S1).
- A304-3. Word stream save and the three PPT structural edits show exact `RuntimeError` from a held child during the native interval, and the root guard controls cover shared and mutable matrices. No deadlock, and post-release state equals the premise.
- A304-4. Read raise, non-bytes, non-seekable, invalid package, write raise, short, invalid and None counts, re-entrant callbacks, PDF refusal and missing path are covered, with call order asserted. Late graph is missing (S2).
- A304-5. Foreign layout and slide, out-of-range position, held, sibling, neighbour, fresh and reopened state are covered, passing on both arms.

## Not found

- **correctness**: no wrong logic in the stage 1 conversions or the stage 2 detaches.
- **contract**: the scope matches the plan. HLD 03, 10 and 12 are updated and match the code. No new file, module, trait, feature flag, unsafe `Send` or core mutex. The cfg(test) `std::sync::Mutex` observer is not a shipping lock.
- **panics**: none added in production code.
- **ooxml**: not applicable. No XML producer or parser changed, and the hash harness does not cover the binding crates.
- **structure**: no wrapper, generic or trait without a second user. `fx304_observe<T>` is instantiated several ways.
- **tests**: beyond S1, S2 and S3, the RED and GREEN controls would fail if the changes were reverted, as the predecessor arm and the mutants show.
