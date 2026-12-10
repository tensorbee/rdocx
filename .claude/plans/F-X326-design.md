# F-X326, Remove the temporary directories the issue435 tests create

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

Draft revision 2 of 2026-11-13. It answers design contract pass 1 (`F-X326-design-contract-pass-1.md` in this folder, sha256 cc6fe94b, 0 defects, 2 smells, 2 nitpicks) by finding ID. The INT adopts the reviewer's rulings. Revision 1 is kept as `F-X326-design.rev1.md` (sha256 8b00863b). The guard, the callers and the regression test are unchanged except for one doc comment sentence (N2), and the reviewer reproduced every revision 1 observation.

| Finding | Where answered | How |
|---|---|---|
| S1 | HLD impact | The HLD 12 paragraph now describes what is built: the guards by name, the fact that most other temporary writers remove their output only after their assertions pass, and the F-116 candidate. It no longer states a workspace-wide rule |
| S2 | Approach "The callers", Test matrix T4 and T6, Test plan, A2, Contract closure | M4 added, the root-normalized-metadata loop building its directory by hand. Observed on the prototype: A1 still passes, 20 passed, and only the A2 count rejects it with 8 directories left (`logs/f326r2-m4-direct-bypass-count.log`). T4 now credits the return type for the eleven helpers and A2 for the two direct callers. A2 has no final gate, so a bypass added later is caught only by rerunning that count |
| N1 | Dependency readiness | Five call sites (`integration.rs:38164`, `:38240`, `:38259`, `:38290`, `:39338`) plus the definition at `:38097`, not six callers |
| N2 | Approach "The guard" | The doc comment warns that a temporary guard does not outlive its statement |
| Q-F326-1 | Approach, Open questions | Answered from the backlog row: remove on failure |
| Q-F326-2 | HLD impact, Open questions | Answered: a paragraph in "Test taxonomy", worded as S1 requires |
| Q-F326-3 | Approach, Open questions | Answered: keep `Deref` and `AsRef` |

Revision 1 evidence. Pins: canonical `sprint/s96.1` at f9618d84, where the story was registered under Q-S961-INT-38. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f325-f326-design-1` (called `DESIGN` below). Every run used one `git archive f9618d84` export at `/private/tmp/s961-f325-326-export` with its target at `/private/tmp/s961-f325-326-target`, toolchain 1.97.1 at `~/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin`, `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`. Each count ran the already built integration binary with `TMPDIR` set to a fresh empty directory under `/private/tmp/s961-f326-tmp/<label>/`. All three paths were removed after the runs. Predecessor file hashes are in `DESIGN/logs/predecessor-files.sha256` (`integration.rs` da75ac49). Probes: `DESIGN/probes/f326_count.sh` (the fresh-TMPDIR count), `f326_test_only.py` (adds only the new test), `f326_guard.py` (the prototype), `f326_run.sh` (RED, GREEN and M1 to M3) and `f326_final.sh` (recounts with the predecessor `lib.rs`, the full-binary run and controls). Logs: `DESIGN/logs/f326-base2-count.log` and `f326-base2-libtest.log` (predecessor), `f326-testonly-*` (predecessor plus the new test), `f326-proto2-*` and `f326-proto-full-*` (prototype), `f326-m1-no-cleanup-*`, `f326-m2-keep-on-failure-*` and `f326-m3-file-only-*` (mutants, each with its sha256 and a verified restore), `f326-proto-controls.log`. The earlier `f326-base-*` and `f326-proto-*` runs had the F-X325 prototype attribute in `crates/rpptx/src/lib.rs`, which is inert under default features. `f326-base2` and `f326-proto2` repeat them on the predecessor `lib.rs` with the same counts. The prototype diff is `DESIGN/logs/f326-proto.diff`. The prototype is evidence only and is not a product change.

Revision 2 evidence. Canonical is now 8af7366b. `git diff --name-only f9618d84 8af7366b` lists only planning documents, and in a `git archive 8af7366b` export `crates/rpptx/tests/integration.rs` is da75ac49 and `crates/rpptx/src/lib.rs` dbc0801c, the revision 1 predecessor. Every line cited below holds at 8af7366b. Revision 2 ran in that export at `/private/tmp/s961-f325-328-export` with its target at `/private/tmp/s961-f325-328-target` and fresh `TMPDIR`s under `/private/tmp/s961-f325-328-tmp/<label>/`, all removed after the runs. `f326_count.sh` now takes `F326_TARGET`, `F326_TMP` and `F326_FEATURES` from the environment, with revision 1's paths as defaults. Rebuilding the prototype from `f326_test_only.py` and `f326_guard.py` on the 8af7366b predecessor gives 62e5218a again, revision 1's file. The prototype keeps revision 1's doc comment. N2's added sentence is a comment and changes no build. New probe `DESIGN/probes/f326r2_run.sh` (M4 and the composition with F-X328). New logs: `f326r2-m4-direct-bypass-count.log` and `-libtest.log`, `f326r2-combined-default-*`, `f326r2-combined-reduced-*` and `f326r2-combined-controls.log`.

## Problem

`issue435_temp_directory` (`crates/rpptx/tests/integration.rs:38097-38104`) returns a fresh `rpptx-issue435-<label>-<pid>-<ordinal>` path under `std::env::temp_dir()`. Every caller creates the directory and writes one file into it, and only one caller removes it:

| Caller | Location | File | Removes the directory |
|---|---|---|---|
| `issue435_shared_opc_refusal_reaches_presentation_and_stored_file_validation` | `:38164-38181` | `fault.pptx`, twice | Only after its last assertion passes (`:38183`) |
| `issue435_fault_deck` | `:38235-38246` | `<name>.pptx` | No, returns the file path |
| `issue435_raw_zip_fixture` | `:38251-38287` | `<name>.pptx` | No, returns the file path |
| `issue435_clean_deck` | `:38289-38295` | `clean.pptx` | No, returns the file path |
| `issue435_stored_metadata_uses_loader_normalization_for_all_metadata` | `:39338-39340` | `candidate.pptx`, eight times | No |

The eight named fault builders (`issue435_bogus_in_sptree` `:38302` to `issue435_short_table_row` `:38468`) wrap `issue435_fault_deck` and return its path. The returned paths feed the issue435 tests from `:38489` to `:39374`. `git grep -n "issue435_temp_directory\|rpptx-issue435"` finds no other producer in any crate, and every test that reaches one of these helpers is named `issue435_*`.

Observed on the predecessor (`f326-base2-count.log`), `cargo test -p rpptx --test integration issue435` in a fresh `TMPDIR`: 19 passed, 0 failed, 439 filtered out. Before 0 entries, after 60 entries, all 60 `rpptx-issue435-*` directories. Per label: `root-normalized-metadata` 8, `root-group-scan` 7, `stored-root-events` 6, `stored-count` and `stored-unowned` 4 each, `stored-kinsoku` and `stored-metadata-id` 3 each, `stored-metadata` and `stored-precedence` 2 each, and 21 labels with 1. `shared-open` leaves none, because it passed. On a failure every directory, `shared-open` included, stays.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X326, lines 9510 to 9518, "Remove each directory when its test ends, pass or fail, with a control showing a full run leaves none".
- `docs/hld/12-testing-strategy.md`, "Test taxonomy" (line 316). The backlog cites "12-testing-strategy.md test hygiene", but HLD 12 has no such section at f9618d84 (`grep -n -i "hygiene\|temp" docs/hld/12-testing-strategy.md` finds no rule for test temporary files). HLD impact adds the rule to "Test taxonomy".
- Workspace precedent: `TempWorkspace` in `crates/rpptx-cli/tests/integration.rs:16-36` and `crates/rdocx-cli/tests/integration.rs:28`, a path owner whose `Drop` runs `let _ = fs::remove_dir_all(&self.path);`.

## Approach

Test-only, in `crates/rpptx/tests/integration.rs`. The prototype is `DESIGN/logs/f326-proto.diff`.

### The guard

Replace `issue435_temp_directory` with a guard that owns one fixture file in its own fresh directory and removes the directory on drop, in the shape of `TempWorkspace`:

```rust
/// One issue435 fixture file in its own fresh `rpptx-issue435-*` directory.
/// Dropping it removes the directory, so a test leaves nothing behind whether
/// it passes or fails. It dereferences to the file path, as
/// `tempfile::TempPath` does, so the fixture helpers keep their call sites.
/// Bind it to a name for as long as the file is used. A temporary such as
/// `issue435_clean_deck("x").to_path_buf()` drops at the end of its statement
/// and removes the directory with it.
struct Issue435TempFile {
    directory: PathBuf,
    path: PathBuf,
}

impl Drop for Issue435TempFile {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.directory);
    }
}

impl std::ops::Deref for Issue435TempFile {
    type Target = Path;

    fn deref(&self) -> &Path {
        &self.path
    }
}

impl AsRef<Path> for Issue435TempFile {
    fn as_ref(&self) -> &Path {
        &self.path
    }
}

fn issue435_temp_file(label: &str, name: &str) -> Issue435TempFile {
    static COUNTER: AtomicU64 = AtomicU64::new(0);
    let ordinal = COUNTER.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    let directory = std::env::temp_dir().join(format!(
        "rpptx-issue435-{label}-{}-{ordinal}",
        std::process::id()
    ));
    fs::create_dir_all(&directory).unwrap();
    let path = directory.join(name);
    Issue435TempFile { directory, path }
}
```

Every caller already wanted exactly one file in one fresh directory, so the guard takes the file name and creates the directory itself. The directory name format, the counter and `std::env::temp_dir()` are unchanged. `Drop` ignores a removal error, as `TempWorkspace` does, so a cleanup failure never turns into a second panic during unwinding.

### The callers

- `issue435_fault_deck`, `issue435_raw_zip_fixture`, `issue435_clean_deck` and the eight fault builders return `Issue435TempFile` instead of `PathBuf`. Their bodies replace the three lines `issue435_temp_directory`, `fs::create_dir_all`, `dir.join` with one `issue435_temp_file(label, name)` call.
- The shared-open test and the root-normalized-metadata test take `issue435_temp_file("shared-open", "fault.pptx")` and `issue435_temp_file("root-normalized-metadata", "candidate.pptx")`. The shared-open test drops its trailing `fs::remove_dir_all(directory).unwrap();`, because the guard now owns that removal.
- No test body changes otherwise. Each use site passes the value as `&path` to a `&Path` parameter (deref coercion), as `&path` or `path` to a `P: AsRef<Path>` parameter (`rpptx::validate_presentation_file`, `Presentation::open`, `OpcPackage::save`, `fs::read`, `fs::write`, `fs::File::create`), or calls a `Path` method (`display`, `parent`, `is_file`). The prototype compiled with no other change.

The return type covers the eleven helpers: one that builds a path by hand no longer type-checks against its callers. It does not cover the two direct callers, which could build a path inline instead of calling `issue435_temp_file`. A1 exercises only `issue435_clean_deck`, so the A2 directory count is the one observation that sees such a bypass (M4).

A guard moved into `fs::read(path)` as the last use of a loop iteration drops after the read returns, which is the end of that iteration's use. A guard in a fault table such as `issue435_parsed_validation_keeps_its_original_route_outcomes` (`:38510-38536`) lives until its loop iteration ends.

### The regression test

Directly after `issue435_clean_deck`:

```rust
#[test]
fn issue435_fixture_directories_are_removed_pass_or_fail() {
    let mut legs = Vec::new();
    let passed = issue435_clean_deck("cleanup-pass");
    let directory = passed.parent().unwrap().to_path_buf();
    assert!(passed.is_file(), "{}", passed.display());
    drop(passed);
    legs.push(("pass", directory.exists()));

    let failed = std::sync::Mutex::new(None);
    let outcome = std::panic::catch_unwind(|| {
        let fixture = issue435_clean_deck("cleanup-fail");
        *failed.lock().unwrap() = Some(fixture.parent().unwrap().to_path_buf());
        assert!(fixture.is_file(), "{}", fixture.display());
        panic!("issue435 cleanup probe, an intended failure");
    });
    assert!(outcome.is_err());
    let directory = failed.into_inner().unwrap().expect("the failing leg ran");
    legs.push(("fail", directory.exists()));
    assert_eq!(legs, [("pass", false), ("fail", false)]);
}
```

The second leg unwinds a panic through the guard, which is what a failing assertion in any issue435 test does. The test uses only items present at f9618d84, so it compiles on the predecessor, where `issue435_clean_deck` returns a `PathBuf` and `drop` removes nothing. libtest captures the probe's panic message with the test's output, so a passing run prints nothing. Tests always unwind here. The only `panic = "abort"` profile is `release-cli` (`Cargo.toml:154-156`), which tests do not use. A killed or aborted process still skips `Drop`, which is outside "pass or fail".

### Keep on failure, decided no

The backlog says "pass or fail". The F-116 test keeps its candidate on failure on purpose (`ten_slide_write_api_deck_validates_and_reopens`, `:14825-14838`). It prints the path and SHA-256 ("retained until assertion passes") because its candidate is compared against a reviewed external pin and native acceptance, so the actual bytes are the diagnosis. The issue435 fixtures are deliberately faulty decks rebuilt from source by rerunning the one test. No issue435 test prints a path for later inspection. The only path in a message is `issue435_stored_issues` (`:38552-38554`), which names the file beside the validation error that is the diagnosis. Keeping on failure would let a failing branch accumulate exactly the directories this story removes, and would narrow a user-registered promise. M2 rejects it. Q-F326-1 is answered from the backlog row.

### Interaction with F-X328

F-X328 (registered at 8af7366b under Q-S961-INT-39) gates the render-only items of the same file so it compiles with only `default-template`. Its prototype gates no issue435 item, and the hunks are disjoint. Applying this story's two probes on top of the F-X328 prototype gives a file (aa1d9cb4) that passes the 20 issue435 tests and leaves 0 directories in both the default profile and the `default-template`-only profile, with clippy `-D warnings` clean in both and rustfmt clean (`f326r2-combined-*`). Whichever story lands second re-applies its edit by content.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Each issue435 fixture directory is removed when its owner drops | `issue435_temp_file`, `issue435_fault_deck`, `issue435_raw_zip_fixture`, `issue435_clean_deck`, the eight fault builders, the shared-open and root-normalized-metadata tests | `Issue435TempFile::drop` | Pass, unwinding failure, a full filtered run, a full binary run |
| Fixture bytes and test outcomes unchanged | The 19 existing issue435 tests | Unchanged builders | Per-test outcomes before and after |
| Excluded | `rdocx-cli` `issue435_cli_*` tests, which already use `TempWorkspace`. Other `rpptx` temp writers (`f116_temp_path`, `rpptx-f225-*`, `rpptx-m21-*` and others) | Not issue435 producers, not in the backlog row | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `issue435_temp_file(label: &str, name: &str) -> Issue435TempFile`, test-private | Creates `temp_dir()/rpptx-issue435-<label>-<pid>-<ordinal>` and returns the guard for `<that>/<name>`. Panics if the directory cannot be created, as the three-line form did | Replaces `integration.rs:38097-38104` and the callers' `create_dir_all` | A1, A2 |
| `Issue435TempFile::drop` | Removes the directory and everything in it. Ignores a removal error. Runs on normal scope end and during unwinding | `TempWorkspace` precedent, `rpptx-cli/tests/integration.rs:32-36` | A1, A2, M1 to M3 |
| Direct callers | Both reach the guard through `issue435_temp_file`. A hand-built path leaks | Shared-open test `:38164`, root-normalized-metadata test `:39338` | A2, M4 |
| Product source | Unchanged | Test-only diff | A4 |

## Dependency readiness

The backlog declares `**Depends on**: none` (`docs/hld/14-development-backlog.md:9514`). `docs/sprints/BACKLOG.md:908` and `docs/sprints/CURRENT_SPRINT.md:65` read `pending`. `issue435_temp_directory` dates from 81825ba7 (F-X280c). `crates/rpptx/tests/integration.rs` last changed at f70055f6 (F-X301), 82d55a77 (the F-X307 pin) and e7cc614b (F-X308), none of them in the helper or its five call sites (`:38164`, `:38240`, `:38259`, `:38290`, `:39338`, definition `:38097`). Re-pin at the claim Base by content: `issue435_temp_directory` is still the only producer of `rpptx-issue435-*`, it still has those five call sites, and the fixture helpers still return `PathBuf`. Another story that adds an issue435 fixture before the claim gets the guard too.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `issue435_fixture_directories_are_removed_pass_or_fail` | `[("pass", false), ("fail", false)]`. Predecessor `[("pass", true), ("fail", true)]` | The guard on pass and on unwinding | New test in `crates/rpptx/tests/integration.rs` | Workspace test in `/verify --full` |
| A2 | `cargo test -p rpptx --test integration issue435` in a fresh empty `TMPDIR` | After the run, 0 `rpptx-issue435-*` entries and no other entry. Predecessor 60. It is the discriminator for the two direct callers, M4 leaving 8 | Every issue435 producer | Fresh-TMPDIR count, `f326_count.sh` | none. No gate reruns this count, so a bypass added after this story is caught only by rerunning it |
| A3 | `cargo test -p rpptx --test integration` with no filter, in a fresh empty `TMPDIR` | 0 `rpptx-issue435-*` entries after the run, the backlog's "full run leaves none" | The whole integration binary | Same probe with an empty filter | none |
| A4 | Existing outcomes | The 19 predecessor issue435 tests pass on both with the same names. No product file changes. `cargo clippy -p rpptx --all-targets --all-features -- -D warnings` and `cargo fmt --all --check` pass | Existing tests, lint, format | Same runs, `f326-proto-controls.log` | `/verify --full` |

Semantic predecessor RED: A1 and A2, both observed (`f326-testonly-libtest.log`, `f326-base2-count.log`). A3 is GREEN-only evidence for the backlog's full-run control, observed on the prototype (`f326-proto-full-count.log`): 433 passed, 1 failed, 25 ignored, 56 s, 0 entries of any kind left. The one failure is `fx216_two_frozen_corpus_merges_preserve_inputs_counts_and_current_graphs` ("required frozen F216 corpus", NotFound), because the gitignored `/corpus/` is absent from a `git archive` export. It is environmental and unrelated, and it passes in the canonical tree, which has the corpus. A4 is a control, observed with the predecessor `lib.rs` (`f326-proto-controls.log`, clippy exit 0, `rustfmt --edition 2024 --check` exit 0).

Backlog promises: each directory removed when its test ends, pass or fail (A1, Approach), a control showing a full run leaves none (A2 for every issue435 producer, A3 for the full binary), independent review and its own labelled commit (checklist), no product source change (A4), harness unchanged (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| T1 | Pass leg, guard dropped at scope end | Directory gone | M1, an empty `Drop`, observed `[("pass", true), ("fail", true)]` and 64 directories |
| T2 | Fail leg, guard dropped while unwinding | Directory gone | M2, removal guarded by `!std::thread::panicking()`, observed `[("pass", false), ("fail", true)]` and 1 directory |
| T3 | Directory and file | The directory, not only the file, is gone | M3, `fs::remove_file(&self.path)` in `Drop`, observed `[("pass", true), ("fail", true)]` and 64 directories |
| T4 | Every producer in one filtered run | 0 left | A helper that bypasses the guard no longer type-checks, because the eleven helpers return `Issue435TempFile`. The two direct callers are covered by A2 only, see T6 |
| T5 | Whole binary | 0 issue435 entries left | A non-issue435 test reaching an issue435 producer outside the filter |
| T6 | A direct caller building its path by hand | 0 left | M4, the root-normalized-metadata loop back to a hand-built `std::env::temp_dir()` directory. Observed: A1 passes, 20 passed, 8 directories left, one per loop iteration. Only A2 rejects it |

M1 and M3 leave 64 because the prototype also drops the shared-open test's explicit removal, which adds its two directories to the 60 and the 2 of the new test. Omitted axes: the other `rpptx` temp writers in the Consumer map are not issue435 producers, and the story does not cover them.

## Rejected alternatives

- Return `(Issue435TempFile, PathBuf)` or read a `.path` field at every use. About 60 use sites change, and `let (_, path)` would drop the guard at once.
- A process-wide root directory removed at exit. libtest has no exit hook, and an aborted run would still leave it.
- Remove each directory at the end of each test body. It runs only on pass, the failure the backlog names.
- Keep on failure through `std::thread::panicking()`. See "Keep on failure, decided no", and M2.
- Add the `tempfile` crate as a dev-dependency. The workspace has no `tempfile` (`grep -n tempfile Cargo.toml crates/*/Cargo.toml` finds nothing), and `TempWorkspace` already shows the shape in a few lines.
- Share `TempWorkspace` from the CLI test binary. It lives in another crate's test binary, and a shared module means a new file, which needs asking first.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Predecessor: the claim Base with only the new test added, own `CARGO_TARGET_DIR`, build first, then `TMPDIR=<fresh>/ cargo test --locked --offline -p rpptx --test integration issue435`, listing the fresh directory before and after | A1 RED `[("pass", true), ("fail", true)]`, A2 RED 62 directories (60 plus the new test's 2), the other 19 tests pass |
| local scoped | regression | Fixed source, the same command | A1 GREEN, A2 GREEN 0 entries, 20 passed |
| local scoped | regression | Fixed source, the same with no filter | A3, 0 `rpptx-issue435-*` entries. Worker worktrees lack the gitignored `/corpus/`, so the corpus-reading tests fail there for that reason only. Record them as environmental, not as passed. The final workspace run in the canonical tree covers them |
| local scoped | regression | Mutants on the fixed source, each with its sha256 and a verified restore, each with the filtered count. M1 empty the `Drop` body. M2 wrap the removal in `if !std::thread::panicking()`. M3 replace the removal with `fs::remove_file(&self.path)` | M1 and M3 RED in both legs and 64 left. M2 RED in the fail leg only and 1 left. All three observed on the design prototype |
| local scoped | regression | M4 on the fixed source, with sha256 and a verified restore: in `issue435_stored_metadata_uses_loader_normalization_for_all_metadata`, replace `issue435_temp_file("root-normalized-metadata", "candidate.pptx")` with a directory built by `std::env::temp_dir().join(format!("rpptx-issue435-root-normalized-metadata-{}-{malformed}-{}", std::process::id(), renamed.replace('/', "_")))`, `fs::create_dir_all` and `dir.join("candidate.pptx")`, then the filtered count | A1 GREEN, A2 RED with 8 left. Observed on the design prototype |
| local scoped | risk rider | `cargo clippy -p rpptx --all-targets --all-features -- -D warnings`, `cargo fmt --all --check`, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full` with the hash harness | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/12-testing-strategy.md`, "Test taxonomy": after the six-category table (line 328) and before "The hash harness hashes inflated selected OOXML members", add the paragraph "The `rdocx-cli` and `rpptx-cli` integration binaries own their temporary directories through `TempWorkspace`, and the `rpptx` issue435 fixtures own theirs through `Issue435TempFile`. Each guard's `Drop` removes its directory, so those tests leave nothing behind whether they pass or fail. Most other temporary writers in the `rpptx` and `rdocx` integration and regression binaries remove their output with an explicit call after their assertions pass, so a failing run keeps it. The F-116 ten-slide candidate is kept on failure on purpose, with its path and SHA-256 printed." This gives the backlog's "test hygiene" reference a home and states what is built, not a workspace rule. The reviewer counted 36 `temp_dir()` sites in `crates/rpptx/tests/integration.rs`, 29 in `crates/rdocx/tests/integration_test.rs` and 6 in `crates/rdocx/tests/regression_test.rs`.
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- No row of `.claude/skills/risk-routing.md` is triggered. No product source, parser, unit, layout rule, crate edge, public item, feature, binding or file changes. The new type and its three trait implementations are private to one integration test binary and implement standard traits only, so the "new trait" row does not apply.

## Hash harness

Unchanged. The diff is confined to `crates/rpptx/tests/integration.rs`, which the harness does not build.

## Implementation checklist

- [x] Re-pin the claim Base by content as Dependency readiness states
- [x] Predecessor RED for A1 and A2 with only the new test, own target, fresh `TMPDIR`
- [x] Test-only change: the guard, the eleven helper return types, the two direct callers
- [x] GREEN for A1 to A3, then M1 to M4 with sha256 and restore
- [x] A4 controls
- [x] HLD 12 paragraph
- [x] Independent `/microscope` review
- [x] Labelled commit `F-X326, remove the temporary directories the issue435 tests create`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every producer of an `rpptx-issue435-*` directory is in the Problem table, and each now goes through `issue435_temp_file`, which is the only constructor of the guard. For the eleven helpers the return type makes a bypass a type error. For the two direct callers a bypass compiles and is seen only by the A2 count (M4), which no gate reruns after this story. Pass, unwinding failure, every issue435 producer and the whole binary each have an A-ID. No public item, XML placement, numeric conversion, cache or performance budget is involved. Every open question is answered.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F326-1 | F-X326 A1, M2 | Remove the directory on failure too, or keep it for diagnosis as F-116 does | Answered: remove. The backlog row registered under Q-S961-INT-38 says "Remove each directory when its test ends, pass or fail" (`docs/hld/14-development-backlog.md:9518`). Reviewer ruling, adopted by the INT on 2026-11-13 |
| Q-F326-2 | F-X326 HLD impact | Where the backlog's "test hygiene" reference lands, since HLD 12 has no such section | Answered: a paragraph in "Test taxonomy", not a new section, describing what is built (S1). Reviewer ruling, adopted by the INT on 2026-11-13 |
| Q-F326-3 | F-X326 Approach | `Deref<Target = Path>` and `AsRef<Path>` on the guard | Answered: keep both. The type exists for its `Drop`, which is the case reduction CLAUDE.md asks for. `Deref` serves the `&Path` parameters and `Path` methods, and `AsRef<Path>` the generic `P: AsRef<Path>` parameters. Reviewer ruling, adopted by the INT on 2026-11-13 |

## INT approval, 2026-11-13

The claude INT approves revision 2 (sha256 860deecb) after design contract passes 1 and 2, the last with 0 defects, 0 smells and 1 nitpick (`.claude/reviews/F-X326-design-contract-pass-2.md`). The reviewer confirmed the composition with F-X328's draft in the same file, with 0 temporary directories left in both profiles. The pass 2 nitpick is for the implementer: the HLD 12 paragraph also names the existing `F251OracleArtifacts` and `F252OracleArtifacts` Drop guards. Removal on failure follows the backlog row's pass or fail wording.

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f326-impl-1`, and the worker ticked them in its behaviour commit. Predecessor RED left 62 directories and the fix left 0 in the filtered and the full binary runs, M1 to M4 behaved as planned, and independent microscope pass 1 ended at 0 defects and 0 smells. Its nitpick is an AS_BUILT note: the A2 count catches a root-normalized-metadata bypass but not a shared-open bypass that keeps its pass-only removal, the reviewer's surviving M5, which is an accepted residual.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for F-X328, which edits the same test file. It actually passed predecessor RED and fixed GREEN by directory count, mutants M1 to M4, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope pass 1 at 0 defects and 0 smells. The source is integrated at `dc0f8b82cc8cc7888c90be110ee961325cc3d6db`, the squash of the reviewed worker head `a4c677cc`. Every final sprint obligation stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
