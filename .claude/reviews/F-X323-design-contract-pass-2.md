# F-X323 design contract pass 2

Reviewer: independent design contract reviewer, S96.1. I did not write the draft or pass 1.

Subject: `F-X323-design.md`, sha256 dcc7ac86f77f2377b347fb3988638a5f22dfce32baee38cdc6e9498f4fdeabe9, draft revision 2 of 2026-11-13. Revision 1 (`F-X323-design.rev1.md`, sha256 65e396b4) and pass 1 (`F-X323-design-contract-pass-1.md`, sha256 b5418af1) match the hashes the plan cites.

Pins. Every `crates/rdocx` citation below was read at d1d597b7. Canonical `sprint/s96.1` was e1118639 when this pass started and is now 6283bf73. `git diff --stat d1d597b7 6283bf73` touches only `docs/sprints/CURRENT_SPRINT.md` (10 inserted lines), so no `crates/` or `docs/hld/` line has moved. I also read the uncommitted F-X306 worktree `rdocx-s961-f-x306-claude` (claim 2107127b), the uncommitted F-X301 worktree `rdocx-s961-f-x301-claude` (claim 983d8b4e), `.claude/plans/F-X306-design.md` and `.claude/plans/F-X286-design.md` at d1d597b7, the drafter's probe `probes/probe_f323_rev2.rs` and the `f323r2-*` logs.

One run. A `git archive sprint/s96.1` export at `/private/tmp/s961-f323-cp2-export`, own target `/private/tmp/s961-f323-cp2-target`, toolchain 1.97.1 with `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`, ran one appended lib probe twice (the first fixture differed by a shape id, see D1). Both paths were removed with `rm -r` afterwards and `ls -d` confirms they are gone. No tracked file changed.

## Verdict

1 defect, 1 smell, 4 nitpicks. Revise. D1 needs an INT routing decision before the plan can be approved.

## Pass 1 findings against revision 2

| Pass 1 | Status | Evidence in revision 2 |
|---|---|---|
| S1, one engine checked | Closed | The fixture primes the bundled engine with `layout_with_fonts_and_bundled_fallback(&[])` (plan :150), which inserts into `bundled_fallback_layout_engine` (`document.rs:54361-54393`, insert at `:54385-54386`). A4 asserts both engines (:157). M4 is defined (:193) and `f323r2-m4-drops-bundled-engine.log` reads `slots after owned replacement: [false, false, true, false, false]` and `A4 ... true false` |
| S2, reopen replaces the result | Closed | Read order is pinned once (:150). A4 slots first, then A1, A2, A3, and the reopen saves `result.clone_for_staging()`. :104 also records the second hazard. `cached_layout` recreates the normal engine through `get_or_insert_with` (`document.rs:30043`), and `f323r2-m3-drops-normal-engine.log` shows the normal engine `false` in the immediate read and `true` after A2. The pinned order is what M3 needs. See N1 for A6 |
| S3, omission sentence | Closed | :109 now says ordinary shipping source retains the deterministic engine and only the overlay omission endpoint, NativeAll and PythonAll keep it empty. See N4 for the exact line |
| S4, memo staleness | Not closed. Superseded by D1 | :118-120 keep the question open and report that no input changes the memo's answer. I constructed one |
| N1 | Closed | :58 names `deterministic_toc_page_values(&provisional)` at `field.rs:3942`, reading `:14072-14073` |
| N2 | Closed | :58 names `content_control.rs:1845` (reopen `:1846-1848`), `:4362` (reopen `:4368`) and `bibliography.rs:1899` (reopen `:1903`). All three read as cited |
| N3 | Closed | The filter at :194 names real tests. Both control logs list the same 12 tests, `test result: ok. 12 passed` and `exit 0` |
| N4 | Closed | A3 compares the primed layout with a `Debug` snapshot taken before the replacement (:139, :150, :156). The probe's held leg does the same |
| N5 | Closed | Re-pinned at d1d597b7 (:23). The cited lines read as cited, for example `:52695` `let mut origin = self.take_staged_commit_origin();` |

## What holds, re-derived

- **Cause and fix.** `try_replace_all_expected_owned` (`document.rs:52685-52722`) moves only the engines (`:29317-29334`), edits `self` in place through `replace_batch` (`:53495-53514`), and returns through `finish_staged_candidate` (`:29336-29360`), which swaps only engines. Neither `replace_batch` nor `flush_to_package` (`:31837`) reads a layout, so no cache is repopulated inside the loop and a clear at entry is sufficient. The two clears reproduce the only difference between `clone_for_staging` (`:27329-27403`) and a field copy in the four layout slots (`:27395-27398`).
- **Route sweep.** I grepped every path that rewrites the main part or reassigns `document` outside tests. All `replace_batch` callers other than the owned bridge stage on `clone_for_staging` (`:51946`, `:51963`, `:52640`, `:52665`). The regex routes do too (`:53628`, `:53647`, `:53674`). `content_control.rs:232-256` edits `self` and calls `invalidate_layout`. `comparison.rs:1458-1462` and `:3452-3459`, and `document.rs:1675`, edit a `clone_for_staging` candidate. The `canonicalize_*` reassignments at `:27471` to `:28844` run inside `prepare_staged_package` (`:30591`, calls at `:30645-30647`), and the fragment projections at `:33750-33807` run on a candidate (`:1511`, `:1542`, `:1685`). `take_staged_commit_origin` has exactly the four callers the plan lists. Only the batch bridge has the cause, as the plan says. N3 adds one by-value consumer to the table.
- **Discrimination.** M1 and M2 each flip a different cache leg, and M3 and M4 each flip a different engine leg in the immediate read, all observed in the `f323r2-m*` logs with recorded sha256. The single `assert_eq!` over the leg vector turns each into RED.
- **F-X306 composition.** The F-X306 worktree threads `deterministic_layout_engine` through `take_staged_commit_origin`, `finish_staged_candidate` and this function's finish call. That hunk is more than 20 lines below the insertion after `:52695`, so the two diffs do not share context lines. Its owned leg in `fx306_deterministic_engine_history_is_local` reads only the engine slot, a tracked layout, caller-font layouts and a cold copy, never `staged`'s completed cache. Under F-X306 the next `layout_deterministic` reuses the carried engine, which A306-2 requires to equal cold, so A1 still holds.
- **F-X286 overlay.** No overlay endpoint governs the normal or bundled engine slots (`F-X286-design.md:458-485` names only the new deterministic slot), so A4 holds in every overlay mode.
- **HLD and harness.** `docs/hld/03-architecture.md:326` contains the anchor sentence and neither worker edits that paragraph (F-X306 edits near `:2140`, F-X301 appends after `:4046`). `generate_all_samples.rs:557` calls `replace_all` and the examples have no `_owned(` call, so the harness is unchanged.

## Defects

### D1. The unsavable memo is made stale by a text-box-only replacement, on both routes

Plan :87, :95, :116-120, :182, :228, :234. Backlog `docs/hld/14-development-backlog.md:9488`.

The plan keeps `unsavable_body_edit_cache` on the owned route ("Kept, cleared by the same flush", :95) and reports at :120 that "No input was found where a text-only change alters the answer". Such an input exists. Two body paragraphs that each declare a second prefix for the Word namespace, and whose only difference is the text of a VML text box:

```xml
<w:p xmlns:q="W_NS"><w:r><w:t>A</w:t></w:r><q:fldSimple q:instr=" PAGE "><q:r><q:t>7</q:t></q:r></q:fldSimple><w:r><w:pict><v:shape id="s1" style="width:100pt;height:40pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>One</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>
<!-- the same paragraph again with Two in the text box, then a plain Tail. paragraph -->
```

The document is opened through `Document::from_package`, saved and reopened, its memo is primed with `unsavable_body_edit()`, and `("Two", "One", None)` is applied. The replacement reaches only the text box, so the typed model is unchanged at the flush and the memo survives (`document.rs:32688-32690`). The raw pass then rewrites the main part and re-parses `self.document` without touching the memo (`:53997-54001`, regex twin `:53831-53834`). The two owners are now identical, which makes them ambiguous (`:4522-4545`, error at `:4880-4885`). Probe output at the canonical tree:

```text
base One/Two:  memo Some(None) | fresh None | preflight None | edit+save None
base One/One:  memo Some(Some("cannot identify retained `p` nested namespace owner after mutation")) | fresh same | preflight same | edit+save same
owned after Two->One (count [1]):  memo Some(None) | fresh Some("cannot identify ...") | preflight None | edit+save Some("cannot identify ...") | reopened Some("cannot identify ...")
public replace_all, primed (count 1):  memo Some(None) | fresh Some("cannot identify ...") | preflight None | edit+save Some("cannot identify ...")
public replace_all, unprimed (count 1):  memo None | fresh Some("cannot identify ...") | preflight Some("cannot identify ...") | edit+save Some("cannot identify ...")
```

So after a successful replacement, `preflight_checked_paragraph` (`:42614-42622`, through `refuse_unsavable_body_edit` at `:42606-42611`) accepts an edit whose save then fails, and it refuses the same edit when the memo was not primed. That is stale derived state with an observable wrong answer, exactly the class this story exists to fix. The backlog asks to "Invalidate exactly the caches the replacement makes stale". The plan narrows that to the two layout caches on the strength of the :120 claim, with no recorded decision (:234 reads "None open"). `.claude/commands/design.md` requires an explicit decision for a scope reduction.

The memo is a shared defect, so parity with `clone_for_staging` (:87) does not settle it. Every text replacement route that reaches a main-part text box keeps a stale memo. The narrowest fix covering both routes is one memo reset at the two raw re-parse sites, `replace_in_xml_parts` (`:53997-54001`) and `replace_regex_in_xml_parts` (`:53831-53834`), which is the same rule the flush already applies when the model it holds changes.

Required:

- Replace :120 with the constructed input and its observations.
- Add an Open questions row for the INT, with all affected F-IDs and A-IDs. Option one folds the memo reset at the raw re-parse sites into F-X323, with its own A-ID, predecessor RED on the input above for the owned and borrowed routes, and a mutant that deletes the reset. Option two keeps F-X323 to the layout caches, registers a new F-ID for the memo, and records that narrowing against the backlog sentence. I recommend option one, because it is one line per site and the story is about stale state after a replacement.
- Under either option, rewrite the :95 row and the :182 rejected alternative so they no longer depend on the memo being correct. Under option one, the test matrix must show which wrong placement each new leg rejects (owned-only reset through `invalidate_layout`, reset only in the literal route, reset only in the regex route).

## Smells

### S1. The plan does not state how it composes with F-X301

Plan :106-110, :142-146.

F-X301 is `in-progress` (`docs/sprints/BACKLOG.md:883`) and edits `crates/rdocx/src/document.rs` in its worktree: the layout input payloads become `Arc` (pin lines `:54452`, `:55108`, `:55176`, `:55684`), and the new `fx301_native_engines_start_cold_stay_separate_and_hold_replaced_bytes` reads `bundled_fallback_layout_engine` directly. Its retained media registry lives inside the very engines this plan carries through `origin` and asserts in A4. The F-X286 amendment for it says the registry fact "moves with an Engine" (`F-X286-design.md:399-434`). The plan names F-X300, F-X306 and the overlay, but not F-X301. The composition is benign. F-X323 adds no picture, its legs compare `Debug` text rather than `Arc` identity, and none of the touched lines is near `:52695`. That should still be written down, as it is for F-X306. Add a bullet under Approach that says F-X301's registry rides the carried engines unchanged, add F-X301's status to Dependency readiness, and extend the integrated-second rule at :110 and :146 to rerun `cargo test -p rdocx --lib fx301` beside the F-X323 test.

## Nitpicks

- **N1.** Plan :150, :159. The pinned order names A4, A1, A2 and A3 but not A6. A6 compares saved bytes. If it saves `result` itself before A1 to A3, `to_bytes` may install a reopened candidate (`document.rs:30443-30456`) and hide the stale caches on the predecessor. Place A6 last, or say its save uses a staging clone as A3 does. The drafter's probe already runs it last.
- **N2.** Plan :44. `grep -rn "_owned(" crates/rdocx-wasm crates/rdocx-cli` does not "find no caller". It returns 59 `to_owned(` lines (31 in `crates/rdocx-cli/src/commands.rs`, 28 in `crates/rdocx-cli/tests/integration.rs`). Use `grep -rnE "(replace|picture)[a-z_]*_owned\("`, which finds nothing there. The conclusion holds.
- **N3.** Plan :58. `commit_template(&mut self, mut candidate: Self)` (`document.rs:53489-53492`) is another by-value consumer of a candidate. Its caller reopens first (`template.rs:2912`, commit at `:2914`) and it calls `invalidate_layout` before `commit_staged_mutation`. Add it to the commit row. The verdict does not change.
- **N4.** Plan :109. `.claude/plans/F-X306-design.md:398` is the adoption paragraph and supports the NativeAll and PythonAll reading. The omission endpoint text, "Under omission the slot therefore stays empty", is at `:396`. Cite `:396` to `:398`.

## Counts

Defects 1, smells 1, nitpicks 4.

Verdict: revise
