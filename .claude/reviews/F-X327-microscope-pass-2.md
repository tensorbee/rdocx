# F-X327, microscope, pass 2

**Reviewed**: the uncommitted worktree diff of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x327-claude` on `work/f-x327-claude`, claim Base 49e4c4ce. 4 files, 350 insertions, 6 deletions. `git diff | shasum -a 256` gives bd4dcf3aa3a0848439e912dd7f30195cf2db7d6e370aa3e06c49baf2c04dc1ed, equal to custody `pass2/f327-impl.diff`. The resulting files match `pass2/final-file-sha256.txt`: `field.rs` 85c4d0b7 (unchanged since pass 1), `regression_test.rs` d5c4c627, HLD 10 961c5c9a, HLD 14 29a1f60a (unchanged since pass 1).
**Contract**: `.claude/plans/F-X327-design.md` revision 2 with the section "INT clarification, HLD 10 field outcome wording" recorded on canonical at 7e689ec2 (`.claude/plans/F-X327-design.md:247-249` there).
**Reviewer**: independent microscope reviewer, the pass 1 reviewer
**Verdict**: 1 defect, 0 smells, 2 nitpicks

## Method

`git archive` export of 49e4c4ce at `/private/tmp/s961-f327-mic2-export` with `pass2/f327-impl.diff` applied and every file hash checked. Own target `/private/tmp/s961-f327-mic2-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. Each state swapped only `field.rs`, checked its sha256 and restored 85c4d0b7.

| Run | `field.rs` | Result |
|---|---|---|
| Extended test | fixed 85c4d0b7 | GREEN |
| Extended test | base 8b1027df | RED on evaluate off, evaluate explicit off, update off, mail merge off (`header:/word/header2.xml`) and evaluate retyped first part (`header:/word/headerFirst1.xml`). Equal to `pass2/logs/base-planned.log` |
| Extended test | M9 7b931b32, the custody file and byte equal to my pass 1 M9 | RED only on evaluate unreferenced footnote, the footnote SEQ turning `KeepStored` |
| Numbering switch probe, below | fixed 85c4d0b7 | D1 |
| `cargo fmt --all --check`, `prose_check` on HLD 10 and HLD 14 | | Pass, 0 violations |

`field.rs` is unchanged since pass 1, where the full `regression_test` binary passed (2532 passed, 0 failed, 7 ignored) and M2 and M3 were rerun. I parsed the writer's pass 2 logs for M2 to M5 and M9 with custody `tools/legs.py`. Each leg split equals `pass2/RUNS.json`.

## Defects

### D1, the corrected HLD 10 sentence still names a REF case that does not keep its stored display
`docs/hld/10-bindings-spec.md:2787-2789`, from the INT clarification at `.claude/plans/F-X327-design.md:249` (canonical 7e689ec2)

The sentence now says that in an unplaced even part "SEQ and STYLEREF keep their stored display, as REF does with `\p` or a numbering switch". The SEQ, STYLEREF, plain REF and `\p` parts are right. The numbering switch part is not. I bookmarked a level 2 list item ("sub item", displayed 1.1) and an unnumbered paragraph in the body, then put the same REF fields in the laid-out odd header and the unplaced even header, setting off:

| Field | Unplaced even header | Laid-out odd header |
|---|---|---|
| `REF NumTarget \n` | `Resolved("1")` | `Resolved("1")` |
| `REF NumTarget \r` | `Resolved("1.1")` | `Resolved("1.1")` |
| `REF NumTarget \w` | `Resolved("1.1")` | `Resolved("1.1")` |
| `REF NumTarget \n \t` | `Resolved("1")` | `Resolved("1")` |
| `REF NumTarget \r \h` | `Resolved("1.1")` | `Resolved("1.1")` |
| `REF Plain \n` (unnumbered target) | `Resolved("plain para")` | same |
| `REF NumTarget \p` | `KeepStored`, "REF relative source lacks an accepted physical binding" | `KeepStored`, "REF relative position is unavailable across story owners" |

The cause is in the code the clarification cites. `evaluate_ref` passes the caller's numbering as an `Option` (`crates/rdocx/src/field.rs:18145-18149`), and `numbered_reference_text` (`crates/rdocx-layout/src/style_resolver.rs:81-116`) uses it only for `\r`, where `relative_to` falls back to full context without it. No branch returns an error for a missing source. So a REF with a numbering switch resolves in an unplaced part, the same as in a laid-out header.

This is the same invariant as pass 1 D1, the HLD 10 outcome sentence, so the ID is kept. Pass 1 contributed to it. Its D1 said `evaluate_ref` "needs `current_field_source` only for `\p` and the numbering switches", which describes which branches read the source, not which ones keep the stored display. The clarification repeated that phrase. Pass 1's suggested wording named only `\p`.

Fix: remove "or a numbering switch" from the HLD 10 sentence and the INT clarification, for example "There SEQ and STYLEREF keep their stored display, as REF does with `\p`, while other fields, plain REF and REF with a numbering switch included, evaluate normally." The clarification text is approved plan text, so the INT has to record the change. The test (`crates/rdocx/tests/regression_test.rs:10640-10959`) has no numbering switch REF, so nothing pins either version. One `REF … \n` to a numbered target in the even part would pin it.

## Smells

None.

## Nitpicks

- `/Users/atulsharma/rdocx-temp-custody-20261112/s961-f327-impl-1/f327-impl.diff:1`. The top-level custody `f327-impl.diff`, `f327-impl-field.diff`, `diff-sha256.txt` and `final-file-sha256.txt` were overwritten at 16:06 with the pass 2 subject. The top-level `RUNS.json:14` still names fe536c2e, so custody no longer holds the pass 1 subject that pass 1 reviewed. `pass2/` already holds the new subject. Restore the pass 1 files from the worker's history if they exist, or record the overwrite in `MANIFEST.txt`.
- `crates/rdocx/tests/regression_test.rs:10896-10910`, `:10923-10926`. As the writer notes, the even STYLEREF is `KeepStored` in the "on" leg too, because this one-page document never prints an even page. So the leg proves STYLEREF keeps its stored display when unplaced only through the different diagnostic, "lacks an accepted physical binding" against "page selection requires one actual placement". That diagnostic does name the missing owner, so the leg pins the right cause. A STYLEREF in the odd header, which pass 1 observed resolving to "Heading text", would show the contrast directly. Optional.

## Pass 1 findings

| Pass 1 finding | Status | Evidence |
|---|---|---|
| D1, HLD 10 says REF keeps its stored display | Open as D1 above for the numbering switch clause. Closed for plain REF | HLD 10 now says plain REF evaluates. The test pins `REF Target Resolved("Heading text")` and the cache `("REF", "Heading text", Some(false))` after update (`regression_test.rs:10898-10915`, `:10931-10937`) |
| Nitpick 1, footnote leg holds no field | Closed | The footnote gains `= 2+3` and SEQ (`:10793-10804`) and expects `{body} \| {placed}` (`:10953-10956`). M9 is RED only on that leg |
| Nitpick 2, mail merge leg checks only the count | Closed | The leg now compares the even header caches after merging `Name = Ann`: MERGEFIELD `("MERGEFIELD", "Ann", Some(false))`, against `("MERGEFIELD", "NAME", Some(true))` after a plain update (`:10862-10872`, `:10938-10941`) |
| Nitpick 3, kind-agnostic predicate | Accepted as an AS_BUILT note | Not yet in `docs/sprints/AS_BUILT.md` on canonical 3db45a63 or in this diff. It is expected at completion |
| Nitpick 4, the predicate covers any future omission | Accepted as an AS_BUILT note | Same |

## New legs

- **Plain REF** resolves to the bookmarked heading text, and `update_fields` rewrites its cache with `w:dirty` false. This is the corrected HLD claim, not a fixture accident: the target is a body bookmark and `evaluate_ref` reads `self.bookmarks` without a source (`field.rs:18118-18122`).
- **STYLEREF** keeps "stale style" with `w:dirty` true and the no-binding diagnostic. See the second nitpick for why the contrast rests on the diagnostic.
- **MERGEFIELD** merges to "Ann" with `w:dirty` false and keeps "NAME" dirty on a plain update. A fix that dropped the unplaced part from `general_parts` would turn it into "outside its established evaluation context", which the leg rejects.
- **Footnote** with fields kills M9, a relaxation the existing controls also kill.
- Update count 11 is the 8 of pass 1 plus the REF, STYLEREF and MERGEFIELD in the even header.

Nothing else in the diff changed. `field.rs` is byte equal to pass 1, HLD 14 is byte equal, and the test changes are confined to the F-X327 test.

## Not found

- **correctness**: product code unchanged since pass 1, which found none.
- **contract**: the test and HLD 10 now follow the INT clarification except for the D1 clause.
- **panics, ooxml, structure**: no product change.
- **tests**: base RED and fixed GREEN reproduced, M9 discriminated, rustfmt clean.

## Cleanup

The export, target and probe directory under `/private/tmp/s961-f327-mic2-*` were removed with `rm -r` after the runs.

Verdict: not ready. 1 defect (D1, the numbering switch clause in HLD 10 and the INT clarification). It is a text correction and needs the INT.
