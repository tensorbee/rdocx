# F-X321 design contract pass 4

Reviewer: independent design contract reviewer, S96.1. I wrote passes 2 and 3 and did not write the draft.

Subject: `F-X321-design.md`, sha256 b9a205eca70bdeb8e8c18683c2cce732105e5ac6dd72760311970f02b6ab4d4d, draft revision 4 of 2026-11-13. `probes/k13_record.sh` hashes to 9a8f4733e5f83986f8a195f64399860caf9441fa33ab12b44269a7ce790faabd and `probes/f321_transcribe.py` to 3bfdf288, both as the plan states. The plan block at `:106-147` is the script body without its header comment.

## Base and method

Canonical `sprint/s96.1` was ed05c5b1 when I started and is now 2fa1bdd6. The commits after the plan's f32b593f pin touch only plans, reviews, `docs/hld/14-development-backlog.md` and the sprint trackers. 2fa1bdd6 adds the CURRENT_SPRINT section "F-X298 README example repair". It routes the repair of `crates/rdocx-oxml/README.md:42` as an F-X298 documentation fix landing before the F-X321 claim.

I ran everything in a `git archive ed05c5b1` export at `/private/tmp/s961-f321-cp4-export`, with a throwaway git index, toolchain 1.97.1, and `python3` as Homebrew Python 3.14.7, the interpreter the INT shell resolves. I applied `f321_bump_rev3.py` (`106 edits`), ran `cargo update --workspace --offline` (26 `Updating` lines) and committed. Before each run I created `target/sentinel/keep.txt`, and I called the script from a shell with `CARGO_TARGET_DIR=/private/tmp/s961-f321-cp4-target` set.

- **Run 1, the script unchanged on the bumped tree:**
  - It printed `pass 2 still moved member bytes or counts`, then `fixed at pass 3`, and both validators passed.
  - It printed `k13: oxml-layout N 9,719,039, headroom 766,721`.
  - It then exited 1 in the README gate with `error[E0308]: mismatched types` in the `rdocx-oxml` example, as the plan reports at `:159`.
  - `set -e` stopped it before `rm -r target/package`, so `target/` held `debug`, `package` and `sentinel`.
- **Run 2, after `git checkout -- .` and the plan's `.into()` stand-in committed:**
  - Exit 0 in 83 seconds, `pass 2 still moved`, `fixed at pass 3`.
  - It printed `k13: oxml-layout N 9,719,053, headroom 766,707`, and every README example compiled.
  - The `oxml-layout` README row reads `9,719,053 compressed bytes, 14,842,126 member bytes, 92 members`, and `ARCHIVE_MEASUREMENTS` holds `"oxml-layout": (9_719_053, 14_842_126, 92)`, so N equals both.
  - `target/` kept `debug` and `sentinel/keep.txt`, and `target/package` was gone.
  - `/private/tmp/s961-f321-cp4-target` was never created, so the `unset` took effect. 23 files changed.
- **INT steps 2 to 4 on the same tree:**
  - I set the HLD 15 sentence to 9,719,053 and 766,707 in the plan's wording.
  - I ran `git add scripts/readme_doctests.py README.md crates/*/README.md docs/hld/15-build-and-toolchain.md`. `prose_check --staged` and `prose_check --commit-msg` on `k13_int_commit_message.txt` each reported 0 violations.
  - I committed with `git commit -F`. The commit holds 24 files and `git status --short` is empty, so step 10 can run without `--allow-dirty`.
  - `validate_inventory` and `validate_measurement_evidence` still returned True on the committed tree.
  - I did not run the full `cargo publish --workspace --dry-run`.

The export, including its own `target/`, was removed with `rm -r`, and `ls -d /private/tmp/s961-f321-cp4-*` matches nothing. The `/private/tmp/s961-f321-cp4-target` path never existed. The script's own `mktemp` directory was removed by its `trap`. No tracked file was edited.

## Pass 3 findings against revision 4

| Pass 3 | Status | Evidence |
|---|---|---|
| D1, stopping rule | Closed | `members()` cuts the compressed figure with `sed -E 's/[0-9,]+ compressed bytes, //'` (`:116`, script line 13). The comparison is of consecutive recorder passes, and each pass after the first follows a transcription of the previous one, so equality means the constants match the archive in member bytes and counts. Capped at passes 2 to 4, exit 1 otherwise (`:120-133`). Run 2 fixed at pass 3 |
| D1, source of N | Closed | N comes from `ARCHIVE_MEASUREMENTS["oxml-layout"][0]` (`:139`). Observed equal to the README row in run 2 |
| D1, cleanup | Closed | Only `rm -r target/package` (`:144`). `target/debug` and the sentinel survived. Step 7 (`:155`) states why |
| S1 | Closed | INT steps 1 to 5 (`:176-180`) name the labelled commit, both prose checks and its place before `/verify --full`. Reproduced: clean tree after the commit |
| N1 | Closed | `export CARGO_NET_OFFLINE=true` at script line 7 covers the transcriber's internal recorder run |
| N2 | Closed | `:343` reads "against 4,936,099 bytes at 0.15.0 before the encoded assets" |

## Fresh findings

### Smells

#### S1. The README example repair is in A6 but not in the claim gate, and Q-F321-4 is still Open

Plan `:264` (claim gate), `:268` (INT repairs), `:283` (A6), `:362` (checklist), `:382` (Q-F321-4).

A6 says the README gate "needs the `rdocx-oxml` README example migrated first (Q-F321-4)", which is right. The claim gate at `:264` still names only F-IDs, each "`done` or covered by an approved dependency-prefix checkpoint", and the first checklist item (`:362`) checks only that set. A dependency-prefix checkpoint does not reach the README gate, which runs only under `--full` (`.claude/commands/verify.md:179-180`). So F-X298 being checkpointed does not prove that the example was repaired.

If F-X321 is claimed without the repair, `k13_record.sh` exits 1 at its README gate line. It does so after transcribing and with `target/package` left behind, as run 1 shows. The plan's only handoff (`:164`) is for a dependency resolution failure, so a worker has no stated path.

The INT has now answered the question. 2fa1bdd6 records the repair as an F-X298 documentation fix landing before the F-X321 claim. Q-F321-4 (`:382`) still reads "Open, for INT routing".

Fix:
- Record the answer and its provenance (2fa1bdd6) in Q-F321-4.
- Add "the F-X298 README example repair of `crates/rdocx-oxml/README.md` has landed" to the claim gate at `:264`, beside 82d55a77 at `:268`, and to the first checklist item.
- Say that a README doctest failure in the script is not a K13 handoff case but a claim gate failure.

### Nitpicks

- **N1.** `:22`, `:264`. The pin is f32b593f and canonical is now 2fa1bdd6. The delta is plans, reviews, HLD 14 and trackers only, so no cited line moved. Re-pin when Q-F321-4 is recorded, since its answer lives at 2fa1bdd6.
- **N2.** `:155`. On a non-zero exit after the fixed point, the script keeps `target/package` and leaves the transcribed files in the tree. That is harmless and arguably useful for diagnosis. Step 3's "is not committed" (`:151`) could say the same for this exit.

## Counts

Defects 0, smells 1, nitpicks 2.

Verdict: revise
