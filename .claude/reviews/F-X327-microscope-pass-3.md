# F-X327, microscope, pass 3

**Reviewed**: the uncommitted worktree diff of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x327-claude` on `work/f-x327-claude`, claim Base 49e4c4ce. 4 files. `git diff | shasum -a 256` gives 30f82f2154bf25fc5f5273c7d230d247087908f1b7649bb194d2f78c50392f07, equal to custody `pass3/f327-impl.diff`. The resulting files match `pass3/final-file-sha256.txt`: `field.rs` 85c4d0b7 (unchanged since pass 1), `regression_test.rs` 9213bce2, HLD 10 c7ac98b9, HLD 14 29a1f60a (unchanged since pass 1). Against the pass 2 subject, only the F-X327 test and the HLD 10 sentence changed.
**Contract**: `.claude/plans/F-X327-design.md` revision 2 with "INT clarification, HLD 10 field outcome wording" (canonical 7e689ec2) and "INT clarification 2, REF numbering switches" (canonical 68ccbe50).
**Reviewer**: independent microscope reviewer, the pass 1 and pass 2 reviewer
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Method

`git archive` export of 49e4c4ce at `/private/tmp/s961-f327-mic3-export` with `pass3/f327-impl.diff` applied and every file hash checked. Own target `/private/tmp/s961-f327-mic3-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. Each state swapped only `field.rs`, checked its sha256 and restored 85c4d0b7.

| Run | `field.rs` | Result |
|---|---|---|
| Extended test and the 9 plan controls | fixed 85c4d0b7 | 10 passed |
| Extended test | base 8b1027df | RED on evaluate off, evaluate explicit off, update off, mail merge off and evaluate retyped first part. Equal to `pass3/logs/base-planned.log` |
| Extended test | M9 7b931b32 | RED only on evaluate unreferenced footnote |
| Extended test | M10 c31a5199, mine: `evaluate_ref` keeps the stored display for a numbering switch when the field has no source, the reading pass 2 D1 rejected | RED on evaluate off, evaluate explicit off, update off and mail merge off. The even `REF Target \n` turns into `KeepStored` with the cache "stale number". GREEN on evaluate on, where the even part is laid out |
| REF switch probe, below | fixed 85c4d0b7 | Agrees with HLD 10 |
| `cargo fmt --all --check`, `prose_check` on HLD 10 and HLD 14 | | Pass, 0 violations |

`field.rs` is unchanged since pass 1, where the full `regression_test` binary passed (2532 passed, 0 failed, 7 ignored). I parsed the writer's pass 3 logs for M2 to M5 and M9 with custody `tools/legs.py`. Each leg split equals `pass3/RUNS.json`.

## Pass 2 findings

| Pass 2 finding | Status | Evidence |
|---|---|---|
| D1, HLD 10 grouped REF numbering switches with `\p` | Closed | `docs/hld/10-bindings-spec.md:2787-2789` now reads "There SEQ and STYLEREF keep their stored display, as REF does with `\p`, while other fields, plain REF and REF with a numbering switch included, evaluate normally." This equals INT clarification 2. The probe below and M10 agree with it |
| Nitpick 1, custody overwrote the pass 1 subject | Closed | `pass1/f327-impl.diff` hashes fe536c2e. I applied it to a 49e4c4ce export and got `field.rs` 85c4d0b7, `regression_test.rs` 7d1cb0f1, HLD 10 bc196830 and HLD 14 29a1f60a, the pass 1 files. `pass1/RESTORED.txt` records the reconstruction, and the top-level `RUNS.json` indexes each pass |
| Nitpick 2, STYLEREF contrast rested on the diagnostic | Closed | The odd header gains a STYLEREF (`crates/rdocx/tests/regression_test.rs:10743-10749`). It resolves to "Heading text" in the off, on and explicit off legs and is cached clean after update (`:10911`, `:10950-10955`), while the even part keeps "stale style" dirty |

## REF switch probe

A body with a two-level list, the level 2 item "sub item" (displayed 1.1) bookmarked `NumTarget` and an unnumbered paragraph bookmarked `Plain`. The same REF fields sit in the laid-out odd header and the unplaced even header, setting off and on:

| Field | Unplaced even header (off) | Odd header, and even header when on |
|---|---|---|
| `REF NumTarget \n` | `Resolved("1")` | same |
| `REF NumTarget \r` | `Resolved("1.1")` | same |
| `REF NumTarget \w` | `Resolved("1.1")` | same |
| `REF NumTarget \n \t`, `\r \h`, `\w \d "-"` | resolved | same values |
| `REF NumTarget`, `REF Plain \n` | `Resolved("sub item")`, `Resolved("plain para")` | same |
| `REF NumTarget \p`, `\n \p` | `KeepStored`, "REF relative source lacks an accepted physical binding" | `KeepStored`, "REF relative position is unavailable across story owners" |

Every numbering switch resolves, and only `\p` keeps its stored display. That matches the corrected sentence.

## New legs

- **Numbered heading.** `set_numbering(instance, 0)` on "Heading text" (`regression_test.rs:10677-10686`) makes `REF Target \n` take the numbering branch of `evaluate_ref`. Its "1" comes from the list level, not from the bookmark text, which would be "Heading text". So the leg pins the numbering switch clause, and M10 shows it rejects the wrong reading.
- **Numbering side effects.** The body fields, the even footer and the other documents are unchanged. The update count rises to 13 for the even `REF \n` and the odd STYLEREF.
- **Odd STYLEREF** resolves through its physical owner in all three main legs, so the even part's `KeepStored` is shown to come from the missing owner.

Nothing else changed: product code, HLD 14 and every other test are byte equal to pass 2.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- **correctness**: product code unchanged since pass 1, which found none.
- **contract**: HLD 10 and the test follow both INT clarifications. The HLD 14 outcome sentence is unchanged and still matches the plan. The pass 1 nitpicks 3 and 4, accepted as AS_BUILT notes, are not yet in `docs/sprints/AS_BUILT.md` and are expected at completion.
- **panics, ooxml, structure**: no product change.
- **tests**: base RED and fixed GREEN reproduced, M9 and M10 discriminated, rustfmt clean.

## Cleanup

The exports, target and probe directory under `/private/tmp/s961-f327-mic3-*` were removed with `rm -r` after the runs.

Verdict: approve. 0 defects, 0 smells, 0 nitpicks.
