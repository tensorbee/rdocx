# F-X323, all aspects, pass 1

**Reviewed**: the uncommitted worker diff in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x323-claude` on `work/f-x323-claude`, claim Base 6e2e421f. Two files, 354 insertions and 2 deletions. `crates/rdocx/src/document.rs` gains 352 lines: 10 product lines in `try_replace_all_expected_owned`, 2 in `replace_regex_in_xml_parts`, 2 in `replace_in_xml_parts`, and two tests. `docs/hld/03-architecture.md` changes 2 lines. `git diff` hashes to 954c0ae978173147c02bbc29580382173453f0547ade3334ae6693c7e84edb4c, which matches the custody `f-x323-impl.diff` byte for byte (`cmp` clean). The worker `document.rs` hashes to fb913fa5, as RUNS.json records.

**Verdict**: 0 defects, 0 smells, 4 nitpicks. Approve.

Reviewer: independent microscope reviewer for S96.1. I did not write the plan or the code.

## Contract read

Plan `.claude/plans/F-X323-design.md` revision 3 with its INT approval section (plan :287-289), the D1 routing recorded at d6fe39bc, and design contract passes 1 to 3. Pass 3 is `DESIGN/F-X323-design-contract-pass-3.md` in `~/rdocx-temp-custody-20261112/s961-f321-f323-design-1`. The diff implements exactly the three Approach sites (plan :95-116) and the two HLD sentences (plan :250-254). It adds no type, trait, helper, module, file or public signature.

## Runs

- I made two `git archive 6e2e421f` exports, at `/private/tmp/s961-f323-mic1-fixed` and `/private/tmp/s961-f323-mic1-base`, each with its own target (`-target-fixed`, `-target-base`).
- Both runs used toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the oracle bin first on `PATH`.
- The fixed export applies the custody diff and hashes to fb913fa5.
- The base export applies the same diff, then removes the 10-line clear block and both 2-line resets by exact string match. Its `diff` against `git show 6e2e421f:crates/rdocx/src/document.rs` contains only added test lines.
- I appended one probe test, `mic1_probe_f323_routes`, to both exports and to neither worker file. I never used the writer's target.

| Run | Tree | Result |
|---|---|---|
| `--lib fx323_` | base | Both tests FAILED. The leg vectors are exactly the writer's `11-red-legs.txt` Base lines: A4 caches `true true`, A1 `0 true` and `false false`, A2 `0 false false`, A3 `false false false`, A6 layout `1 false`, three A8 legs with `memo computed None`, preflight `None` and save `CANNOT`, A9.5 and A9.6 with `memo computed None`. A9.1 to A9.4 and every engine, held and bytes leg match the fixed values |
| `--lib fx323_` | fixed | 2 passed |
| Plan control filter | base and fixed | 59 tests each. Base 57 passed and 2 failed, fixed 59 passed. The sorted per-test outcome diff is only the two new tests |
| `--lib fx301 fx306` | fixed | 4 passed |
| `--test integration_test checked_body_insertions_refuse_unsavable_namespace_owners_atomically` | fixed | 1 passed |
| `--test integration_test rich_merge` (F-X318) | fixed | 1 passed |
| `cargo fmt --all --check` | worker tree, read only | exit 0 |

## Rulings on the writer's deviations

- **DV1, A6 split. Accepted, see N1.** A6's layout leg compares the borrowed layout with `first`, the owned route's own result (`document.rs:104150-104159`). On the predecessor that result is the stale one, so the leg cannot be a same-on-both control. The design's own predecessor log already recorded this before approval: `DESIGN/logs/f323r3-base-run1.log:366` reads `A6 public count, slots, deterministic equals owned: 1 [false, false, true, true, false] false`. The "if a control differs, stop" rule (plan :206) protects against an unexplained predecessor fact. This one was known, its cause is F-X323's own fault, and the A6 row's stated expectation (plan :201) is unchanged. No plan revision is needed. The control half of A6 is the saved-bytes leg, which is `true` on both trees. The error is in plan :206, which lists A6 among the controls, and that is N1.
- **DV2, HLD 03 :307 wording. Accepted.** It applies pass 3 N4. `changed` in both raw passes (`document.rs:53880-53889`, `:54051-54058`) becomes true when any text-bearing part changes, a header or footer included. The re-parse block then runs and resets the memo even though the main part is unchanged. The new clause states that trigger exactly, and its "and re-parses the main part" qualifier keeps it from claiming a reset for a typed header replacement, which never reaches the block. The :326 sentence matches the plan text verbatim.
- **DV3, labels A9.1 to A9.6. Accepted.** This applies pass 3 N1. The A9 legs map one to one onto the plan's memo legs C1 to C6 (plan :54-61), in that order, and the Test matrix keeps C1 to C9.
- **DV4, mutants on the pre-fmt file. Accepted.** `logs/31-fmt-only.diff` rewraps one expected tuple, `("A6 borrowed count, ...", "1 true")`, inside the test vector. No product line moved, so each M1 to M7 mutation hits the same product line in af1d55a9 and fb913fa5. The mutant diffs in `mutants/m*.diff` touch only product lines at `:52739-52751`, `:53889-53893` and `:54059-54064`. All seven restores verify to af1d55a9 (`logs/10-mutant-restores.log`). I reran GREEN on fb913fa5.

## Focus findings

### Cache clears (`document.rs:52741-52751`)

- **Placement.** The clear runs directly after `take_staged_commit_origin()` and before the replacement loop. On `Ok(Ok(None))`, a mismatch or `Err`, the consumed `self` drops, so a clear on that path publishes nothing. On success, `finish_staged_candidate` (`:29353-29381`) swaps only the three engines and never repopulates a cache. Nothing between entry and finish reads a layout.
- **Poison.** `get_mut().unwrap_or_else(PoisonError::into_inner).take()` is the same form `invalidate_layout` uses (`:30009-30016`). The poison flag survives, and every reader recovers through `into_inner` (`:30052-30055`, `:30106-30109`). My probe poisons both cache mutexes through `catch_unwind` (`L0 poisoned true true`). It then runs an owned replacement, and the result reads `caches [false, false, true]` on fixed, meaning both caches are empty and the deterministic engine is present. Normal and deterministic layouts equal a cold layout. On base the same leg reads `[true, true, true]`, and both layouts equal the pre-edit ones.
- **F-X306 engine slot.** `origin.deterministic_engine` is moved by `take_staged_commit_origin` (`:29343-29346`) and swapped back by `finish_staged_candidate` (`:29372-29379`). The clear touches `deterministic_layout_cache` only, through `get_mut`, so the "locked only after `deterministic_layout_cache`" ordering (`:8489`) is not involved. A1 reads `1 true` on fixed. The first deterministic read after the edit is therefore one layout through the retained engine, and it equals a cold layout.
- **Discrimination of the F-X306 carry.** My mutant M8 adds `origin.deterministic_engine = Mutex::new(None);` after the clears. Both F-X323 tests stay GREEN, which is the plan's stated exclusion (plan :147). `fx306_deterministic_engine_history_is_local` fails (`:98952-98960`, `retained.is_some()`). So that slot is pinned by F-X306, as the plan says, and the composition holds.

### Memo resets (`document.rs:53892-53893`, `:54063-54064`)

- **Form.** Each reset is `OnceLock::new()`, the same assignment as the flush (`:32731-32733`) and `invalidate_layout` (`:30008`). It sits inside the existing `if changed && let Some(doc_xml)` block, after `self.document` is re-parsed.
- **Every text replacement route, probed on the D1 input, primed, `Two` to `One`.** Each line reads count, memo, fresh compute, preflight, save.

| Probe | Base | Fixed |
|---|---|---|
| P1 `replace_text` | `1`, `computed None`, `CANNOT`, `None`, `CANNOT` | `1`, `uncomputed`, `CANNOT`, `CANNOT`, `CANNOT` |
| P2 `try_replace_text` | same stale row | same agreeing row |
| P3 `try_replace_all_expected` | `[1]`, stale | `[1]`, agreeing |
| P4 `replace_all_regex` | `1`, stale | `1`, agreeing |
| P5 `try_replace_all_regex_expected` | `[1]`, `uncomputed`, all `CANNOT` | same. It reopens, never stale (pass 3 N3) |
| P6 owned, hit then miss | `[1, 0]`, stale | `[1, 0]`, agreeing |
| P7 owned, miss then hit | `[0, 1]`, stale | `[0, 1]`, agreeing |
| P8 owned, typed `Tail.` then box | `[1, 1]`, `uncomputed`, all `None` | same |
| P9 owned, box then typed `Tail.` | `Err(CANNOT)` from the second pair's flush | same |
| P10 borrowed `try_replace_all_expected`, box then typed | `Err(CANNOT)`, receiver memo `computed None`, all `None` | same |

  P9 and P10 are the replacement itself refusing, identically on both trees. The receiver stays savable and agrees with itself. No route in scope is still stale.

- **Other in-place re-parse sites.** I grepped every `DocumentModel::unproved(CT_Document::from_xml` in `crates/rdocx/src`. On the replacement routes the only other one is `replace_regex_compiled_checked` (`:53793-53794`), whose sole caller reopens before commit (`:53747`). P5 confirms it is not stale. See N2. The scoped `try_replace_text_at*` routes and `set_story_text` (`:39956-39961`) reopen. The canonicalizers at `:27484-28872` run inside the flush or the reopen. `LocalCellSource::applies` (`:8154-8162`) self-validates by `Arc::ptr_eq` on the part bytes, so the raw pass's `set_part` cannot leave it stale.
- **Wrong-placement mutants.** M5, M6 and M7 match the plan (plan :242): each kills only the memo test, with the legs `11-red-legs.txt` records. My M10 stores an answer instead of emptying the memo (`OnceLock::from(None)` at both sites). It fails the memo test, so A8's memo field rejects the plan's "a reset that stores an answer" (plan :222, C9). My M9 moves both resets outside `if changed`, which makes them unconditional. It survives both tests and every fx306 test. That is an over-reset, which costs a recomputation and cannot give a wrong answer. Pass 3 already classed it as untested by design, so it is not a finding.

### Discrimination

- **A1 to A4.** These legs are RED on base and GREEN on fixed. M1 kills A4 and A2. M2 kills A4, A1, A3 and the A6 layout leg. M3 and M4 kill the A4 engine leg only because the slot read precedes every layout and save read (`:104087-104095`). The `slots` helper comment at `:104035-104037` records that reason.
- **A5.** `fx283_owned_replacement_keeps_order_counts_and_refusal` is in the control filter. It passes on both trees.
- **A6.** The layout leg is RED on base and GREEN on fixed. The bytes leg passes on both. See DV1.
- **A8.** All three routes are RED on base and GREEN on fixed. The owned and literal routes share one site, so no mutant can fail only the owned leg. Pass 3 also notes this.
- **A9.1 to A9.4.** These are unchanged on both trees.
- **A9.5 and A9.6.** Only the memo field moves, from `computed None` to `uncomputed`. This is the plan's stated move (plan :204). Their preflight, save and reopen columns are `None` on both trees.
- **M1 to M7.** They are complete for the under-clear and under-reset placements. The surviving placements I found, M9 and an equivalent move of the clears to after the loop, cannot change an observation.

### Regressions

- **F-X301** (f70055f6, 12242c37). `fx301` passes on fixed. None of its hunks touches the three product sites.
- **F-X306** (6736fab4, fdf478de, 41c27f0f). Both `fx306` tests pass on fixed. M8 shows its owned-route carry is still pinned. `take_staged_commit_origin` and `finish_staged_candidate` are unchanged by this diff.
- **F-X318** (20a0a684). It changes `field.rs` mail merge and adds 6 lines to `document.rs` at `:6343`, away from these sites. `rich_merge` passes on fixed.
- **The plan control filter.** The outcomes are identical on both trees apart from the two new tests.

## Defects

None.

## Smells

None.

## Nitpicks

- N1. `.claude/plans/F-X323-design.md:206` lists A6 among "controls with the same outcome on both". A6's layout leg compares with the owned route's own result, so it is RED on the predecessor. `DESIGN/logs/f323r3-base-run1.log:366` already showed `false`. The implementation follows the A6 row (plan :201) and records the deviation as DV1. Completion should carry the correction.
- N2. `crates/rdocx/src/document.rs:53793-53794`. `replace_regex_compiled_checked` is a third raw re-parse of the main part without a memo reset. It is unobservable, because its only caller, `try_replace_all_regex_expected`, reopens before commit (`:53747`, probe P5). It is left as is, outside the two sites the plan names. It would become stale only if a future caller dropped that reopen.
- N3. `crates/rdocx/src/document.rs:53892` and `:54063`. The comment says "The saved main part changed under the memo", but the block also runs when only a header or footer text box changed and the main part did not. The HLD clause (DV2) states the trigger correctly.
- N4. `crates/rdocx/src/document.rs:104035-104037`. The comment gives the reason for the read order but not that A4 asserts only the normal and bundled engines, leaving the F-X306 deterministic engine to `fx306_deterministic_engine_history_is_local`. The progress notes record this. A reader of the test alone has to infer it.

## Not found

- **correctness.** I found nothing in the three product sites. Placement, poison handling, return paths and the F-X306 engine carry were checked above.
- **contract.** The diff does what plan :95-116 and :250-254 say and nothing more. The INT decision scope, layout caches plus the memo, is met. No API or signature changed.
- **panics.** No new `unwrap`, `expect`, indexing or arithmetic in product code. The only new unwraps are inside `#[cfg(test)]` tests.
- **ooxml.** Not applicable. No parser, serializer or child order changed.
- **tests.** The tests discriminate as shown under Discrimination. Each test has one `assert_eq!` over a named leg vector, as the plan requires (plan :192). Predecessor RED is reproduced independently.
- **structure.** No new trait, generic, wrapper, helper, module, file or flag. The tests are top-level `#[cfg(test)] #[test] fn`s directly after `fx283_owned_replacement_keeps_order_counts_and_refusal`, matching the file's convention.
- **Bindings.** The binding caller of the owned bridge passes `clone_for_staging()`. WASM and CLI have no owned caller. The Python memo consumer reaches only the Native routes probed above. No binding test was required by the plan and none is added.

## Cleanup

`/private/tmp/s961-f323-mic1-fixed`, `-base`, `-target-fixed`, `-target-base` and `-logs` were removed with `rm -r` after the runs. No tracked file in the worker or canonical tree changed.
