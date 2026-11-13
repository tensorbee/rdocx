# F-X323 design contract pass 1

Reviewer: independent design contract reviewer, S96.1. I did not write the draft.

Subject: `F-X323-design.md`, sha256 65e396b41d76b6e8d9831191a17443e1fc6facb8cb40f0af3483472ac33d2bb6, draft revision 1 of 2026-11-13.

Read at canonical `sprint/s96.1` HEAD 695c76c1. The only delta from the draft's pin 38ba5ee8 is in plans and trackers, so every `crates/rdocx` line the draft cites still reads as cited. I also read the uncommitted F-X306 worktree `rdocx-s961-f-x306-claude`, the F-X306 composition text now adopted at `.claude/plans/F-X306-design.md:398`, and the drafter's probes, logs, prototype diff and mutant logs. No build, no tracked change.

## Verdict

Closed after the smells below are addressed. 0 defects, 4 smells, 5 nitpicks. No user decision is needed.

What holds, re-derived rather than taken from the draft:

- **Reproduction.** `try_replace_all_expected_owned` (`crates/rdocx/src/document.rs:52680-52717`) calls `take_staged_commit_origin` (`:29316-29333`), which moves only the two engines. It then edits `self` in place through `replace_batch` (`:53490-53509`). That function never calls `invalidate_layout`, and neither does `replace_in_xml_parts` (`:53973-54005`). `finish_staged_candidate` (`:29335-29356`) swaps only the engines back. `cached_layout` (`:30026-30049`) and `cached_deterministic_layout` (`:30080-30099`) return any present `Arc`. `f323-base-run2.log` shows zero invocations and `equals_fresh false` for both caches and the PDF. The probe compiles at the pin and prints every leg without panicking. The reproduction is sound.
- **Route sweep.** `take_staged_commit_origin` has exactly four callers (`:36194`, `:36237`, `:52197`, `:52690`). The scoped bridge returns only through `reopen_prepared_staged_with_limits` (`:52515`). Both picture bridges return only through `prepare_and_reopen_staged` (`:36416`). A reopen builds caches `None` (`:29964-29967`). Only the batch bridge edits in place. For the other `finish_staged_candidate` consumer, `commit_staged_mutation`, I searched non-test layout calls on a non-`self` receiver in `crates/rdocx/src`. They are `field.rs:3464`, `:3756`, `:3942` (through `deterministic_toc_page_values`, `:14072-14073`) and `:28643`. Each is followed by an invalidation (`field.rs:4402`, `document.rs:35179`) or a reopen (`field.rs:3838`, `:3859`, `:3940`, `:3989`, `:28653`) before commit. The Python caller passes `clone_for_staging` (`crates/rdocx-py/src/document.rs:13152`). No WASM, CLI, example or integration test calls the batch bridge. The sweep is complete. Only one publisher has the cause.
- **The two clears.** `clone_for_staging` (`:27328-27401`) differs from a field copy only in the four layout slots (`:27394-27397`). The two engines already travel through `origin`. The two clears therefore leave the consumed document in exactly the derived state of a borrowed candidate. Every other derived field (`unsavable_body_edit_cache`, `styles_part_cache`, `main_body_scans`, `main_part_blocks`, `parsed`) is copied or shared by `clone_for_staging`, so it keeps the same policy on both routes.
- **Engine retention.** The fix does not touch either helper or either engine slot. The `L1` engine leg stays `true` on the prototype, and M3 shows it going `false`.
- **F-X306 composition.** The F-X306 worktree adds `deterministic_layout_engine` to `StagedCommitOrigin`, `take_staged_commit_origin` and `finish_staged_candidate`, and threads it through this function's finish call. Those are lines disjoint from the prototype's insertion after `:52690`. Its owned-route leg in `fx306_deterministic_engine_history_is_local` reads only the engine slot, a tracked layout and a caller-font layout after the owned replacement. Those are uncached routes, so no F-X306 test depends on the stale cache, as the draft states.
- **Mutants.** M1, M2 and M3 each flip a distinct leg in the logs (`f323-m1-normal-only-kept.log`, `f323-m2-deterministic-kept.log`, `f323-m3-drops-engine.log`). With the single `assert_eq!` over the leg vector, each is RED. The sha256 records and the restore hash match the prototype file.
- The Hash harness reasoning holds. `crates/rdocx/examples/generate_all_samples.rs` uses only the borrowing route.

## Smells

### S1. The engine contract says both engines but the test checks one

`F-X323-design.md:107`, `:117`, `:137`, `:151`, `:173`

The Consumer map and Behavior contracts promise "Its reusable engines are those of the consumed document". A4 and M3 cover only `normal_layout_engine`. The fixture never primes `bundled_fallback_layout_engine`. `owned_transaction_preserves_complete_engine_mutexes` (`document.rs:64540-64571`) shows the cheap way: `layout_with_fonts_and_bundled_fallback(&[])` primes it. Prime it in the fixture and add it to the A4 leg, with M3 extended or a sibling mutant that drops `origin.bundled_engine`. Otherwise narrow the contract text to the normal engine.

### S2. The A3 reopen leg can replace the result before later legs read it

`F-X323-design.md:130`, `:136`, `:137`

`Document::to_bytes(&mut self)` assigns `*self = candidate` when publication is normalized (`document.rs:30442-30455`). The reopened candidate has empty caches and empty engines. If the test calls `result.to_bytes()` before it reads the A4 engine leg or the A1 and A2 cache legs, those legs read a reopened document. The A4 control would then fail on both sources, or a cache leg would pass for the wrong reason. Fix the order in the plan. Either read A1, A2 and A4 first, or take the reopen bytes from `result.clone_for_staging().to_bytes()`, as the F-X306 worktree test does.

### S3. The F-X306 omission sentence misstates shipping behaviour and cites the wrong line

`F-X323-design.md:95`

"Under the F-X286 private overlay's DeterministicEngine omission ... the deterministic slot stays empty in shipping source" reads as if shipping source keeps the slot empty. Per `.claude/plans/F-X306-design.md:398` (adopted at 695c76c1) and `CLARIFICATION-r4.md:129`, ordinary shipping source retains the deterministic engine. The slot stays empty only when the private overlay's omission endpoint is active. The cited `CLARIFICATION-r4.md:117` is the F-X300 L8 Weak-count assertion, not the omission text. The conclusion stands, that F-X323 asserts no deterministic slot retention. It stands because that retention is F-X306's A306-2 and the overlay may suppress it. Reword the sentence and fix the citation.

### S4. The memo parity argument for rejecting `invalidate_layout` hides a shared staleness question

`F-X323-design.md:75`, `:83`, `:162`

The draft rejects `invalidate_layout` because it would clear `unsavable_body_edit_cache` where the borrowed route does not, for a raw-part-only replacement. But `compute_unsavable_body_edit` reads the main-part bytes and the typed model (`document.rs:42513-42527`). `replace_in_xml_parts` rewrites a main part and re-parses `self.document` (`:53988-53999`) without clearing the memo, on both routes. The flush clears it only when the typed model changed before the raw pass (`:32687-32689`). So after a text box replacement in `word/document.xml`, the memo may be stale on both routes. That is outside the backlog's two layout caches, and parity is the right scope for F-X323. But "The two explicit clears say exactly what is stale" overstates it. Record this as an unverified shared observation for INT routing, and keep F-X323's scope to the two layout caches.

## Nitpicks

- **N1.** `F-X323-design.md:46`. "The four non-test staging sites" names three functions. The fourth layout is `deterministic_toc_page_values(&provisional)` at `field.rs:3942` inside the TOC rebuild. Name it.
- **N2.** `F-X323-design.md:36`, `:44-46`. The sweep claims every function taking `Document` by value, but does not name `content_control.rs:1845` (`publish_candidate`), `content_control.rs:4362` (`publish_form_document`) or `bibliography.rs:1899` (`publish_source_collection`). All three reopen before `commit_staged_mutation`, so the verdict is unchanged. List them under the commit row.
- **N3.** `F-X323-design.md:174`. The filter `redaction_cache` matches no test name. `redaction_cache_identity` is a helper, and its test users are `redaction::tests::redaction_failure_is_atomic` (`redaction.rs:2195`) and `comparison::tests::issue425_ordered_field_guards_reject_unwitnessed_facts` (`comparison.rs:30328`, use at `:30784`). Also, `owned_transaction_preserves_complete_engine_mutexes` (`document.rs:64540`) and `owned_transactions_match_borrowed_routes_and_keep_real_clone_control` (`:63976`) already exist at the pin and did not run in `f323-proto-controls.log`. Include them in the predecessor control run, not only at implementation.
- **N4.** `DESIGN/probes/probe_f323_reopen.rs`. `held_arc_still_old` compares `format!("{held:?}")` with itself, which is always true. The plan rightly does not use it, because A3 compares PDFs. Do not port it. To observe that the held result is unchanged, snapshot its `Debug` text before the replacement and compare afterwards.
- **N5.** `F-X323-design.md:11`, `:92`. The pin is 38ba5ee8. HEAD 695c76c1 adopted the F-X306 composition clarification into `.claude/plans/F-X306-design.md`. Section E is unchanged at `:160-180`. Re-pin at the claim Base, as `:126` already requires, and cite `:398` for the omission text.

## Counts

Defects 0, smells 4, nitpicks 5.
