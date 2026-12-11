# F-X326, design contract, pass 1

**Reviewed**: draft `F-X326-design.md` in this folder, sha256 `8b00863bed9356dd8506d64d892c4ff78eaf8e81e7f72c9711c6d53ace3cb71e`, 229 lines, with its probes, logs and the prototype diff `logs/f326-proto.diff`.
**Reviewer**: independent design contract reviewer, claude, 2026-11-13. No tracked file was edited and nothing was committed.
**Verdict**: 0 defects, 2 smells, 2 nitpicks

## Pins and environment

- The draft pins canonical `sprint/s96.1` at f9618d84. Canonical is now 5aaed9f2. `git diff --name-only f9618d84 5aaed9f2` lists only `.claude/plans/F-X286-design.md`. `crates/rpptx/tests/integration.rs` in a `git archive 5aaed9f2` export hashes to da75ac49, equal to the draft's predecessor, and `crates/rpptx/src/lib.rs` to dbc0801c.
- Export `/private/tmp/s961-f325-326-cp1-export`, target `/private/tmp/s961-f325-326-cp1-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Every count used a fresh empty `TMPDIR` under `/private/tmp/s961-f326-cp1-tmp/<label>/`, after a separate `--no-run` build. All three paths were removed afterwards.
- Every run used the predecessor `lib.rs` (dbc0801c), so no F-X325 attribute was present. The prototype diff applied cleanly, giving `integration.rs` 62e5218a. Each variant was copied in, run, and the predecessor restored and re-hashed to da75ac49.

## Independent reruns

`cargo test -p rpptx --test integration issue435`, entries in the fresh `TMPDIR` after the run (0 before in every case):

| Variant | integration.rs | Tests | New test observation | Entries left |
|---|---|---|---|---|
| Predecessor | da75ac49 | 19 passed | absent | 60, all `rpptx-issue435-*`, per-label counts equal to the draft's |
| Predecessor plus the new test only | 5d7322d1 | 19 passed, 1 failed | `left: [("pass", true), ("fail", true)]`, `right: [("pass", false), ("fail", false)]` | 62 |
| Prototype | 62e5218a | 20 passed | passes, no panic text in the captured output | 0 |
| M1, empty `Drop` | 4812f578 | 1 failed | `[("pass", true), ("fail", true)]` | 64 |
| M2, removal skipped while panicking | 4df735ff | 1 failed | `[("pass", false), ("fail", true)]` | 1, `cleanup-fail` |
| M3, `remove_file(&self.path)` | 18597e02 | 1 failed | `[("pass", true), ("fail", true)]` | 64 |
| M4, mine, see S2 | 787ec1d9 | 20 passed | passes | 6, all `root-normalized-metadata` |
| Prototype, no filter (A3) | 62e5218a | 433 passed, 1 failed, 25 ignored | passes | 0 entries of any kind |

The one full-run failure is `fx216_two_frozen_corpus_merges_preserve_inputs_counts_and_current_graphs` at `integration.rs:36096`, the gitignored `/corpus/` being absent from an export, as the draft says. `rustfmt --edition 2024 --check` on the prototype file exits 0, and `cargo clippy -p rpptx --test integration --all-features -- -D warnings` exits 0 with no diagnostic.

## Judgement on the questions asked

**Does the guard clean up on pass and on panic?** Yes. The prototype's pass leg and unwinding leg both report `false`, and a full filtered run leaves 0 entries. M2 shows the test separates the two paths. Tests always unwind here. The only `panic = "abort"` profile is `release-cli` (`Cargo.toml:154-156`), which tests do not use. A killed or aborted process still skips `Drop`, which is outside "pass or fail" and is acknowledged at `F-X326-design.md:176`.

**Does deref-to-path violate "no wrapper that only forwards"?** No. Ruled under Q-F326-3.

**Is the RED and GREEN by directory count sound?** Yes, with one gap. The A1 RED is semantic, an `assert_eq!` with both values, on the predecessor, not a compile failure. The count is taken in a fresh `TMPDIR` after a separate build, before and after, with no foreign entry in any run. The gap is that the count is the only observation that sees a direct caller bypassing the guard, and the plan does not exercise that case (S2).

**Are M1 to M3 complete?** Not quite. They cover the guard's body, the unwinding path and file-versus-directory removal, and all three reproduce. They do not cover a producer that skips the guard (S2).

## Defects

None.

## Smells

### S1, the HLD 12 paragraph states a workspace rule the workspace does not follow
`F-X326-design.md:197`, target `docs/hld/12-testing-strategy.md` "Test taxonomy" (`:316-328`)

The proposed paragraph opens "A test that writes fixture files owns a fresh temporary directory through a guard whose `Drop` removes it". That reads as a rule for every test. The draft's own consumer map excludes the other `rpptx` writers (`F-X326-design.md:134`), and `grep "temp_dir()"` counts 36 sites in `crates/rpptx/tests/integration.rs`, 29 in `crates/rdocx/tests/integration_test.rs` and 6 in `crates/rdocx/tests/regression_test.rs`. Most remove their output with an explicit call after their assertions, for example `rpptx-f225-poppler` at `integration.rs:1538` and `rpptx-m21-corrected-oracle` at `:13183`, and so keep it on failure. My full run leaving 0 entries confirms they clean up on pass, not on failure. Landing the sentence as written creates spec drift that `/audit-spec` would report. Required change: make the paragraph describe what is built. Name the two guards, say the other temporary writers remove their output after their assertions pass, and keep the F-116 sentence. If the INT wants a workspace rule, that is a separate story, not this one's HLD line.

### S2, no mutant covers a direct caller bypassing the guard, and T4 credits the wrong control
`F-X326-design.md:168`, `F-X326-design.md:189`, `F-X326-design.md:221`

T4 says a builder that bypasses the guard is prevented by the return type. That holds for the eleven helpers that now return `Issue435TempFile`. It does not hold for the two direct callers, the shared-open test and the root-normalized-metadata test, which call `issue435_temp_file` inline and could build a path by hand instead. I ran that as M4: the root-normalized-metadata loop goes back to a hand-built `std::env::temp_dir()` directory. The new A1 test still passes, all 20 pass, and only the fresh-`TMPDIR` count rejects it, with 6 directories left. A1 exercises only `issue435_clean_deck`, so it cannot see any producer's bypass. Required change: add M4 to the test plan with the A2 count as its rejecting observation, and correct T4 and the contract-closure sentence to say the return type covers the helpers and A2 covers the two direct callers. A2 has no final gate (`F-X326-design.md:153`), so record that a bypass added after this story is caught only by rerunning that count.

## Nitpicks

- `F-X326-design.md:146`, "its six callers" appears twice. The Problem table (`:15-21`) and `grep -n issue435_temp_directory` both give five call sites, `integration.rs:38164`, `:38240`, `:38259`, `:38290` and `:39338`, plus the definition at `:38097`.
- `F-X326-design.md:44`, the doc comment could warn that a temporary guard does not outlive its statement. `issue435_clean_deck("x").to_path_buf()` compiles through `Deref` and removes the directory at the end of that statement. No current use site does this, which I checked over `integration.rs:38480-39430`, and such a test would fail loudly rather than leak, so this is taste.

## Rulings on the open questions

**Q-F326-1, remove on failure or keep. Ruling: remove. This is answered by source, not open.** The backlog row registered under Q-S961-INT-38 says "Remove each directory when its test ends, pass or fail" (`docs/hld/14-development-backlog.md:9518`). Keeping on failure would narrow a user-registered promise and would need a backlog change. The draft's reasons agree. The fixtures are rebuilt deterministically by rerunning one test, and the one path printed in a message (`issue435_stored_issues`, `integration.rs:38552-38554`) sits beside the validation error that is the diagnosis. F-116 is a different case, because its bytes are compared against an external pin. Record it as answered from the backlog row.

**Q-F326-2, where the HLD rule goes. Ruling: a paragraph in "Test taxonomy", not a new section, worded as S1 requires.** The backlog's "test hygiene" cite has no target in HLD 12 today, and a short paragraph after the category table gives it one without adding a heading for a single fact. Non-blocking once S1 is fixed.

**Q-F326-3, `Deref<Target = Path>` and `AsRef<Path>`. Ruling: approve the `Deref` form.** CLAUDE.md's test is whether a construct reduces the cases a reader must consider. This type exists for its `Drop`, so a fixture directory cannot outlive its owner on any exit path, and the helpers that return it can no longer leak. That is the case reduction the rule asks for. The forwarding impls are not the wrapper's purpose. Both impls are needed. `Deref` serves the `&Path` parameters such as `issue435_saved_xml` and the `Path` method calls. `AsRef<Path>` serves the generic `P: AsRef<Path>` parameters (`fs::write`, `fs::read`, `fs::File::create`, `Presentation::open`, `OpcPackage::save`, `rpptx::validate_presentation_file`), because `&Issue435TempFile` meets that bound only through `Issue435TempFile: AsRef<Path>`. `tempfile::TempPath` is the same shape. The alternative changes about 60 use sites and invites `let (_, path)`, which drops the guard at once. Non-blocking.

## Not found

- **correctness**: the guard removes the directory on scope end and while unwinding. Directory naming, the counter and `std::env::temp_dir()` are unchanged.
- **contract**: the diff is confined to `crates/rpptx/tests/integration.rs`. No product source changes. The 19 predecessor issue435 tests pass on both sources with the same names.
- **panics**: `Drop` ignores the removal error, as `TempWorkspace` does (`crates/rpptx-cli/tests/integration.rs:32-36`), so cleanup cannot cause a second panic while unwinding.
- **structure**: one test-private type with standard trait impls, in the shape of the existing `TempWorkspace`. No new file, crate or dependency.
- **hash harness**: the harness does not build this test binary. Unchanged is correct.
- **dependency readiness**: `**Depends on**: none` (`docs/hld/14-development-backlog.md:9514`) and no source moved since the pin.

Verdict: revise
