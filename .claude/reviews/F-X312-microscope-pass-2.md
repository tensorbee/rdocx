# F-X312, microscope (all default aspects), pass 2

**Reviewed**: `git diff 43d1ab5f` in the worker
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x312-claude`,
uncommitted (`--working`), sha256 ae4ebfbd, equal to
`/private/tmp/s961-f312-impl-1/F-X312.patch`. 7 files, the same as pass 1. The
pass 1 revision is kept as `F-X312.patch.r1` (953f41ab). `RUNS.json` is
0b12ce55, `TESTS-ONLY.patch` r2 is 5865f8d5 and r1 is kept as
`TESTS-ONLY.patch.r1` (4a9563dd). Contract `.claude/plans/F-X312-design.md`,
sha256 ffa547d4, is unchanged. The reviewer ran no cargo or wheel build.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Every pass 1 finding is
closed.

## Pass 1 findings

| ID | Status | Evidence |
|---|---|---|
| S1 | closed | `logs/native-base-signature.log` and `logs/native-fixed-signature.log` both run `cargo test --locked --offline --jobs 2 -p oxml-opc --lib --features digital-signatures signature`. Each compiles `oxml-opc` from its own tree into its own target (`target-base`, `target-fixed`), runs 19 tests with 18 passed and 1 ignored, and exits 0. The ignored test is the existing manual Word for Mac oracle `word_for_mac_recognizes_and_protects_the_created_signature`. The vacuous plan command and the reason it is vacuous are recorded at `.claude/scratch/F-X312-progress.md:141-149` and `:216-217` |
| N1 | closed | Recorded at `.claude/scratch/F-X312-progress.md:128`. The regenerated W6 still fails 15 tests, 17 pass, including A2's unchanged-source leg and `unchanged_relationship_parts_serialize_byte_for_byte` |
| N2 | closed | The reviewer rebuilt `git archive 43d1ab5f` plus `TESTS-ONLY.patch` r2 in a scratch directory. `diff -rq` against `/private/tmp/s961-f312-impl-1/base` is empty. `base/` differs from the worker only in `crates/oxml-opc/src/relationship.rs` (product hunks only) and the three HLD files. The base RED set was rerun from 15:30:02 to 15:31:29 and compiles `oxml-opc`, `rdocx` and `rpptx` from `base/`. The results are unchanged: oxml-opc 17 mismatch lines, rdocx 80, and rpptx panics at `integration.rs:18042` with `a b`. The old tree is kept in `base-r1/`, and `.claude/scratch/F-X312-progress.md:60-70` records the history |
| N3 | closed | `scripts/runs.py` `wheel_build` now emits `as_built_product_source` from `logs/asbuilt.json` instead of hashing the tree at assembly time. `base` and `fixed` are marked "reconstructed" with `document.rs` d6290f3f. That equals Base plus `TESTS-ONLY.patch` r1, as the reviewer computed in pass 1. `fixed2` records `relationship.rs` 746a2d03, the pre-N4 file, and `RUNS.json` `patch.wheels` states that fixed2 predates the test-only N4 edit |
| N4 | closed | `crates/oxml-opc/src/relationship.rs:1688-1694` now pushes a mismatch when the reread item count differs from the input count, before the per-item `zip` |

## Scope of the change since pass 1

- **Patch delta.** `diff F-X312.patch.r1 F-X312.patch` shows only the blob
  index of `relationship.rs`, its test hunk header (`+1646,133` to `+1646,140`)
  and the seven N4 lines. No other file or line changed. Worker `git status`
  shows the same 7 modified files, plus the untracked pass 1 review.
- **Mutant diffs.** Each regenerated `MUTANT-wN.diff` differs from
  `r1/MUTANT-wN.diff` only in the two `---`/`+++` timestamp lines. The hunk
  headers and bodies are identical. Applying each diff to the current fixed
  `relationship.rs` reproduces the mutant tree's file byte for byte. Each
  mutant tree now differs from the worker in `crates/oxml-opc/src/relationship.rs`
  only, so the pass 1 `document.rs` drift is gone. Each diff sha256 matches
  `RUNS.json`.
- **Mutant outcomes.** The rerun at 15:30:21 to 15:31:02 compiles each tree in
  its own target. W1 to W5 each give 31 passed and 1 failed. W6 gives 17 passed
  and 15 failed. The failing tests and mismatch labels are the same as in
  pass 1.
- **TESTS-ONLY r2 against r1.** The only differences are the N4 lines and the
  two `cfg(test)` clippy lines in `document.rs`. The Python and rpptx test
  hunks are unchanged.

## Not found

- **correctness, ooxml, panics, structure**: the product hunks are unchanged
  from pass 1, and the pass 1 checks still hold.
- **tests**: N4 is GREEN on the fixed tree (`fixed-oxml-opc` rerun at 15:30:12,
  108 of 108). It is not RED-relevant on the predecessor, where the counts are
  equal. The fixed rdocx, rpptx, mail merge and Python runs, and the fixed2
  wheel, predate N4. That is acceptable, because N4 lives in `oxml-opc`'s
  `#[cfg(test)]` module, which those dependent builds do not compile.
  `.claude/scratch/F-X312-progress.md:184` and `RUNS.json` `patch.wheels`
  record this.
- **checks**: `checks-r2` in `RUNS.json` records `cargo fmt --all --check`,
  strict clippy on `oxml-opc` with `--all-features`, `prose_check.py` and
  `git diff --check`, each with exit 0.
- **contract, HLD, release-family note**: these are unchanged since pass 1, and
  the note is still at `.claude/scratch/F-X312-progress.md:227`.
