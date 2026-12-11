# F-X326, microscope, pass 1

**Reviewed**: the uncommitted worker diff in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x326-claude`, branch `work/f-x326-claude`, HEAD and claim Base d4bf89dd. Two files, 91 insertions and 30 deletions: `crates/rpptx/tests/integration.rs` (110 lines touched) and `docs/hld/12-testing-strategy.md` (11 added). `git diff` in the worker hashes to ba2ea5bf6dfa3a5ce46bac1d104f7722b361e9c09fcae4fb4e8c96b032495b99 and is byte identical (`cmp`) to custody `F-X326-impl.diff`. Worker files are `integration.rs` 16b031ea and HLD 12 04ef5f87, equal to RUNS.json `fixed_files`.
**Contract**: `.claude/plans/F-X326-design.md` revision 2, sha256 2f293fad, approved at e89969ab, with design contract passes 1 and 2. CURRENT_SPRINT and BACKLOG show F-X326 `in-progress`.
**Reviewer**: independent microscope reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Environment

- `git archive d4bf89dd` export at `/private/tmp/s961-f326-mic1-export`. Predecessor hashes there: `integration.rs` da75ac49, `lib.rs` dbc0801c, HLD 12 fcd16710, equal to RUNS.json `predecessor_files`. The custody diff applied cleanly and gave 16b031ea and 04ef5f87.
- One target `/private/tmp/s961-f326-mic1-target`, used only by that export. Each run copied its source file into the export, touched it and checked it with `cmp` and sha256 before building.
- Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Each count ran with `TMPDIR` set to a fresh empty `/private/tmp/s961-f326-mic1-tmp/<label>/`.
- Full binary with `RDOCX_PPTX_CORPUS_DIR=/Users/atulsharma/Documents/projects/tensorbee/rdocx/corpus/pptx`. A `find -newer` against a stamp taken before the run found 0 changed corpus files afterwards.

## Independent reruns

| Run | Source sha256 | libtest | A1 `legs` | Entries left |
|---|---|---|---|---|
| RED, Base plus the new test only | 5d7322d1, equal to the writer's | 19 passed, 1 failed | `[("pass", true), ("fail", true)]` | 62, all `rpptx-issue435-*` |
| GREEN, filtered `issue435` | 16b031ea | 20 passed, 0 failed, 439 filtered out | passes | 0 |
| GREEN, full binary, corpus set | 16b031ea | 434 passed, 0 failed, 25 ignored, 88.16 s | passes | 0 |
| M1, empty `Drop` | 6011b237 | 19 passed, 1 failed | `[true, true]` | 64 |
| M2, removal only when not panicking | 4ebb3537 | 19 passed, 1 failed | `[false, true]` | 1, `cleanup-fail` |
| M3, `remove_file(&self.path)` | 45dca3c6 | 19 passed, 1 failed | `[true, true]` | 64 |
| M4, root-normalized-metadata builds its directory by hand | 32afba9c | 20 passed | passes | 8, one per loop iteration |
| M5, mine, shared-open restored to its predecessor form | 5df72967 | 20 passed | passes | 0 |
| M6, mine, non-recursive `fs::remove_dir` | 4a1c03a7 | 19 passed, 1 failed | `[true, true]` | 64 |
| M7, mine, `issue435_clean_deck("parsed-clean").to_path_buf()` | 3c34a3a4 | 19 passed, 1 failed, `issue435_parsed_validation_keeps_its_original_route_outcomes` | passes | 0 |

My M1 to M4 files are byte identical to the writer's saved mutants. The RED per-label counts equal the plan's 60 plus the new test's 2, and M1, M3 and M6 add the two `shared-open` directories for 64. Every writer number in RUNS.json for these runs reproduced exactly. `cargo clippy --locked --offline --jobs 2 -p rpptx --all-targets --all-features -- -D warnings` on the export exits 0 with no warning or error line. `rustfmt --edition 2024 --check` on the worker file exits 0. `python3 scripts/prose_check.py` in the worker reports 0 violations.

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rpptx/tests/integration.rs:38199`, M5 survives every check. Restoring the shared-open test to its predecessor form (a hand-built `rpptx-issue435-shared-open-*` directory plus the trailing `fs::remove_dir_all(directory).unwrap()`) gives 20 passed and 0 directories, because on a passing run the explicit removal hides the bypass from the A2 count. The plan says A2 "is the discriminator for the two direct callers" (`.claude/plans/F-X326-design.md:177`) and that a direct-caller bypass "is seen only by the A2 count" (`:247`). That holds for the root-normalized-metadata caller (M4), not for a shared-open bypass that keeps a pass-only removal. The implementation itself is correct, the line calls `issue435_temp_file`. The completion record should narrow the claim to "a bypass that leaks on pass", or name M5 as an accepted residual.

## Guard correctness

- Pass and panic. `Issue435TempFile::drop` (`integration.rs:38109-38113`) calls `fs::remove_dir_all(&self.directory)` unconditionally, so it runs on scope end and during unwinding. A1 proves both legs (`:38328-38347`), and M1, M2, M3 and M6 each fail it with a distinct `legs` value or count.
- Already-missing directory. The error is discarded by `let _ =` (`:38111`), so `NotFound` is silent and cannot double panic during unwinding. After the diff nothing else removes an issue435 directory: an `awk` over `:38090-39430` finds `remove_dir_all` or `remove_file` only at `:38111`, because the shared-open test's trailing removal was deleted.
- Construction failure. If `fs::create_dir_all` panics in `issue435_temp_file` (`:38129-38139`), no guard exists and no directory was made. Every later panic in a helper (`package.save(&path).unwrap()` at `:38277`, the ZIP writer in `issue435_raw_zip_fixture` from `:38294`) happens after the guard exists, so a failing fixture build now removes its directory too, which the predecessor did not do.
- Temporaries. I checked all 57 producer call sites, mapping each to its enclosing function. Every one binds to a `let` name, a fixture array element (`:38562-38588`) or a helper's returned `path`. None uses the guard as a statement temporary. The two `fs::read(path)` sites (`:39376`, `:39421`) move the guard into a `P: AsRef<Path>` parameter, so it drops after the read returns. The array in `issue435_parsed_validation_keeps_its_original_route_outcomes` is consumed by value in `for (label, path) in faults`, so each guard lives to the end of its iteration. M7 shows the documented hazard fails loudly: the directory is gone before `Presentation::open` and the test panics with `NotFound`, rather than passing silently.
- Doc comment (`:38097-38103`) is accurate, including the warning that `issue435_clean_deck("x").to_path_buf()` drops at the end of its statement.

## Coverage

- `grep -n issue435_temp_directory` finds no remaining use in any `.rs` file, only in plans, reviews and the backlog row's prose. `git grep rpptx-issue435` finds no other producer.
- The eleven helpers return `Issue435TempFile`: `issue435_fault_deck` `:38267-38283`, `issue435_raw_zip_fixture` `:38285-38318`, `issue435_clean_deck` `:38321`, and the eight fault builders `:38354` to `:38520`. The two direct callers use `issue435_temp_file` at `:38199` and `:39390`.
- All 20 tests that reach a producer are named `issue435_*`, so the filtered run exercises every producer and the full run adds none (0 left in both).
- HLD 12 (`docs/hld/12-testing-strategy.md:330-339`) names four guards. `TempWorkspace` with `Drop` is at `crates/rdocx-cli/tests/integration.rs:14-28` and `crates/rpptx-cli/tests/integration.rs:18-32`, and each file has exactly one `temp_dir()` site, inside that guard. `F251OracleArtifacts` is at `crates/rdocx/tests/integration_test.rs:874-893` and `F252OracleArtifacts` at `crates/rdocx/tests/regression_test.rs:92` and `:438-442`, matching "the `rdocx` integration and regression binaries". "Most other temporary writers" holds: of 36, 29 and 6 `temp_dir()` sites in the three binaries, 33, 28 and 3 sit in an item that also calls a removal, the rest being helpers or guards. The F-116 sentence matches `integration.rs:14825-14838`, which prints the path and SHA-256 and removes only after `assert_eq!`.

## Not found

- **correctness**: nothing beyond the guard notes above.
- **contract**: the diff equals the plan's guard, callers and test, plus the N2 doc lines and the pass 2 nitpick's two extra guard names. No product file changes, so the hash harness is unaffected. I did not rerun the harness. The writer's log reports 49 entries matching.
- **panics**: the new `unwrap` calls are in test fixtures and match the predecessor's three-line form.
- **ooxml**: not applicable, test-only.
- **tests**: A1 rejects M1, M2, M3 and M6. A2 rejects M4. The residual is N1.
- **structure**: one private type and three standard trait impls in one test binary, ruled on in Q-F326-3. No new file, crate, feature or dependency.

## Observations, not findings

- The default-feature build of the integration test binary prints 36 `dead_code` warnings for `F221_*` and `m21_*` items. They are identical on the RED build of the Base, so they predate this diff and are F-X328's scope. The all-features clippy gate is clean.
- The writer's `probes/mutants.sh` mutated the worker file in place and restored it, verifying with `cmp`. The worker file is 16b031ea now, so the restore held.

## Cleanup

All of my paths, `/private/tmp/s961-f326-mic1-export`, `-target`, `-tmp`, `-work` and `-worker.diff`, are removed with `rm -r` after this file is written.

Verdict: approve. 0 defects, 0 smells, 1 nitpick.
