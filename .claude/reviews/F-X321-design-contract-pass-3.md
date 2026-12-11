# F-X321 design contract pass 3

Reviewer: independent design contract reviewer, S96.1. I wrote pass 2 and did not write the draft.

Subject: `F-X321-design.md`, sha256 e2e4cb98d31c9d57d48e1fcc09b590cb62fec03fbad7b8d0cc5f9099f0ba25fb, draft revision 3 of 2026-11-13. Revision 2 is `F-X321-design.rev2.md`. The custody transcriber `probes/f321_transcribe.py` hashes to 3bfdf28843572c9d641b19472d7a8c719f03ff571155dcfa655d3f3f877d385b, and `probes/f321_bump_rev3.py` to 8aae8acb. The pass 2 file the plan cites hashes to a6cebd56, as stated.

## Base and method

Canonical `sprint/s96.1` is f32b593f, the plan's pin. `git diff --quiet e1118639 f32b593f -- scripts/test_sprint_workflow.py` is clean. With line numbers stripped, `git grep -I -E "0\.1[57]\.0"` outside `docs/sprints`, `.claude/plans` and `.claude/reviews` gives identical output at d1d597b7 and f32b593f. No `.cargo/config.toml` is tracked and `~/.cargo/config.toml` does not exist, so with `CARGO_TARGET_DIR` unset Cargo writes to the tree's own `target/`.

The drafter only dry-ran revision 3, so I ran it in a `git archive f32b593f` export at `/private/tmp/s961-f321-cp3-export` with a throwaway git index. Toolchain 1.97.1, Python 3.12.13 as `python3`.

- `f321_bump_rev3.py` printed `106 edits`, and `cargo update --workspace --offline` printed 26 `Updating` lines. Revision 3 differs from revision 2 only in its docstring and comments. I committed the result so the tree was clean.
- I ran the INT block of plan `:124-138` verbatim, up to and including its `grep`, with `CARGO_TARGET_DIR` set in the calling shell so that `unset` was exercised. The archives landed in the export's own `target/package`.
- After the block, `validate_inventory` and `validate_measurement_evidence` both returned True (`27 distinct workspace READMEs and 22 publishable package inventories validated`). I did not run the README doctest compile.
- The fixed-point `diff` of plan `:133-134` was not empty, and exited 1, see D1 below. Two further transcribe and record rounds each still left 3 rows differing in compressed bytes, while member bytes and counts were identical in every round.
- Whole `scripts.test_sprint_workflow` module on the bumped tree with K13: `Ran 251 tests`, `OK (skipped=2)`.
- `oxml-layout` 0.16.0 at f32b593f: the transcribed row is 9,719,036 compressed bytes, 14,842,126 member bytes, 92 members. The pass 3 recorder line the block greps is 9,719,023.

Removed afterwards with `rm -r`: the export with its own `target/`, and `/private/tmp/s961-f321-cp3-target`. `ls -d` confirms neither exists. The `/tmp/k13-pass*.md` files the block wrote are also removed. No tracked file was edited.

## Pass 2 findings against revision 3

| Pass 2 | Status | Evidence |
|---|---|---|
| S1 | Closed in substance, see D1 and S1 below for the commands | `:114-121` records the INT decision. INT repairs before the claim belong to the claim Base (`:118`, `:215`). Every packaged change after F-X321 integrates is the INT's, with a K13 rerun to a fixed point before `/verify --full` and an update of N (`:119`). A6 (`:230`), the Test plan (`:277`) and the HLD impact note (`:290`) agree |
| S2 | Closed | Steps 1 and 5 run with `CARGO_TARGET_DIR` unset (`:103`, `:107`), the recorder's path is cited at `scripts/readme_doctests.py:1282`, and `:103`, `:112` say that "missing generated archive" means a wrong target directory and is not the handoff case. The export run confirms that `unset` sends the archives to the tree's own `target/package` |
| N1 | Closed | At f32b593f the AppVersion tests are at `crates/rdocx/tests/integration_test.rs:1772` and `:1796`. F-X319's 549 added lines fall after them. The fixture is at `crates/rdocx/tests/regression_test.rs:299033`, the HLD 12 wasm-pack pins at `:4207` and `:4687` |
| N2 | Closed | `:21`. The dry-run log has nine `::` lines, and the rev3 comments number T1 to T14 |
| N3 | Closed | `:85`, `:144`, A4, C1, the Test plan and Contract closure now say sixteen methods, fifteen RED, T15 GREEN |
| N4 | Closed | `:290` states N as the 0.16.0 archive size, and `:285-287` use the joined `maineb980e94...` and `ateb980e94...` spelling of the source |
| N5 | Closed | `:289` rewrites `docs/hld/15-build-and-toolchain.md:753-754` |

## Fresh findings

### Defects

#### D1. The INT's fixed-point check cannot pass, and its cleanup deletes the canonical gate's build tree

Plan `:133-140`, `:137`, `:108`, `:313`.

**The check never passes.** The filter `cut -d'|' -f2,3 | sed 's/^[^,]*, //'` is meant to cut off the compressed bytes (`:140`), but it removes nothing. The regex needs a comma followed by a space, and the first comma in every row is the thousands separator inside the compressed figure, for example `125,555`, which is followed by a digit. `echo '| Crates.io archive: oxml-chart | 125,555 compressed bytes, 775,597 member bytes, 6 members | ...' | cut -d'|' -f2,3 | sed 's/^[^,]*, //'` prints the row unchanged. Every row has at least four digits of compressed bytes, the smallest being `rdocx-opc` at 3,951.

On the export the tree validated after the second transcription, which is the true fixed point. The plan's `diff` still reported 9 rows, all differing only in compressed bytes, for example `oxml-layout` 9,719,036 against 9,719,023. Plan `:140` then says to transcribe and record "once more before the gate". I ran two more rounds and each left 3 rows differing in compressed bytes, because every transcription rewrites compressed digits inside the archived README. So under the plan's rule the INT has no terminating condition.

The `grep` at `:136` also reads N from the pass 3 recorder output, 9,719,023, while HLD impact (`:290`) defines N as the compressed bytes of the final transcribed row, 9,719,036. That row is the one in `ARCHIVE_MEASUREMENTS` and the README.

**The cleanup collides with the gate.** `:137` runs `rm -r target` at the root of the integrated canonical tree immediately before `/verify --full`. `/verify` uses the tree's default target. Step 10 reads `target/package` (`.claude/commands/verify.md:218`), and `scripts/docx_authoring_conformance.py:677` and `:890` write `target/docx-authoring-conformance`. The canonical `target/` currently holds `debug`, `release`, `doc`, `maturin`, `wasm32-unknown-unknown`, `docx-authoring-conformance`, `package` and `tmp`, 272 GB in all. Removing it throws away the gate's whole build cache and any final-gate output already written there. That is a `cargo clean` in effect, which `CLAUDE.md:75` forbids ("Never `cargo clean`"). Step 6 and the checklist (`:108`, `:313`) do the same in the worker tree, before `/microscope` and the completion checks rebuild it.

The other questions put to this pass hold:
- The block uses the tree's own `target/` and no other tree's, since no Cargo config redirects it.
- It is otherwise reproducible. On the export it reached a valid record in two transcriptions.
- Run on the canonical tree, it shares the canonical `target/` with the gate. That is correct, because the gate reads the same `target/package`, as long as nothing deletes it.

**Fix.**
- Compare member bytes and counts only, for example `sed -E 's/[0-9,]+ compressed bytes, //'` on both sides, or stop when `validate_inventory` and `validate_measurement_evidence` pass.
- Take N from the transcribed `oxml-layout` entry of `ARCHIVE_MEASUREMENTS` or from its README row, not from the last recorder line.
- Drop `rm -r target` from `:137`. At most remove `target/package`, which K13 and step 10 both regenerate.
- Drop step 6 or reduce it to `rm -r target/package`, and change the checklist item at `:313` to match.

### Smells

#### S1. The INT block leaves the canonical tree dirty before `/verify --full`, with no commit step

Plan `:119`, `:122-140`, A6 `:230`.

The block's transcription edits `scripts/readme_doctests.py` and 22 READMEs, and the INT then edits the HLD 15 `oxml-layout` sentence. `/verify --full` step 10 runs "on the clean integrated tree without `--allow-dirty`" (`.claude/commands/verify.md:225-226`), so the gate cannot pass until those edits are committed. Neither the INT decision nor the block says so.

Fix: after the fixed point, name a labelled INT commit, for example `S96.1, re-record README archive measurements`, holding the K13 files and the HLD 15 N sentence. Require `python3 scripts/prose_check.py` on it, and require it before `/verify --full`.

### Nitpicks

- **N1.** `:129`, `:131`. Inside the transcriber, the second recorder run (`probes/f321_transcribe.py:41`) inherits the caller's environment. The block sets `CARGO_NET_OFFLINE=true` only on its own recorder lines, so the transcriber's run is online-capable. Export `CARGO_NET_OFFLINE=true` once at the top of the block, beside `unset CARGO_TARGET_DIR`, so the offline-first rule of Q-F321-2 covers every run.
- **N2.** `:290`. The new HLD 15 text drops the version qualifier from "4,936,099 bytes before the encoded assets". That figure was measured at 0.15.0 before F-X308, and "against 4,936,099 bytes at 0.15.0 before the encoded assets" keeps it a dated measurement. The rest of the sentence and the following "A new bundled face must be designed against that headroom" read correctly. At f32b593f, N would be 9,719,036, leaving 766,724 bytes.

### HLD 15 sentences

- `:753-754` rewrite (`:289`): accurate for this preparation. Notes are out of scope under U168, and `rdocx_app_version` and clap's `--version` are the only version-derived runtime outputs, as K18 shows. No policy test pins the old sentence: `git grep` for "selected-family notes" in `scripts` and `crates` finds nothing. Optional wording: "The only runtime effects are the version-derived AppVersion stamp and the CLI version."
- `oxml-layout` N sentence (`:290`): correct in substance, apart from D1's source for N and N2.

## Counts

Defects 1, smells 1, nitpicks 2.

Verdict: revise
