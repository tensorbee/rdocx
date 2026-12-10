# F-X323, Return the current layout after an owned text replacement

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

Draft revision 3 of 2026-11-13 answers design contract pass 2 (`DESIGN/F-X323-design-contract-pass-2.md`, sha256 15f9207a, 1 defect, 1 smell, 4 nitpicks) by finding ID. Revision 2 is kept as `DESIGN/F-X323-design.rev2.md` (sha256 dcc7ac86) and revision 1 as `DESIGN/F-X323-design.rev1.md` (sha256 65e396b4). Pass 2 closed every pass 1 finding except S4, which its D1 supersedes. The revision 2 finding table for pass 1 is kept in `F-X323-design.rev2.md`.

| Finding | Where answered | How |
|---|---|---|
| D1 | INT decision, Problem, Approach, A8, A9, Test matrix C6 to C8, Rejected alternatives, Test plan | The reviewer's input makes the unsavable memo give a wrong answer after a text-box-only replacement on every route. Under the INT decision the memo is one of the caches the replacement makes stale, so the plan resets it at the two raw re-parse sites. Predecessor RED is observed on the owned, literal and regex routes. M5, M6 and M7 each reject one wrong placement. The policy row and the rejected `invalidate_layout` alternative no longer depend on the memo being correct |
| S1 | Interaction with F-X301, Dependency readiness | F-X301 integrates first. Its media registry rides the carried engines unchanged. The rerun rule adds `cargo test -p rdocx --lib fx301` |
| N1 | Acceptance fixture | A6 is read last |
| N2 | Problem | The binding search is `grep -rnE "(replace|picture)[a-z_]*_owned\("` |
| N3 | Owned and consuming routes | `commit_template` is in the commit row |
| N4 | Interaction with F-X306 | Cited as `.claude/plans/F-X306-design.md:396-398` |

Pins: canonical `sprint/s96.1` at f32b593f. Since d1d597b7 it gained 82d55a77 (a test-only pin in `crates/rpptx/tests/integration.rs`), the F-X319 integration 07975428 and its checkpoint f32b593f, and tracker commits. `crates/rdocx/src/document.rs`, `template.rs`, `content_control.rs`, `bibliography.rs`, `html.rs`, `comparison.rs`, `crates/rdocx-py/src/document.rs` and `docs/hld/03-architecture.md` are unchanged since d1d597b7, so their cited lines hold. F-X319 changed `crates/rdocx/src/field.rs`, so every `field.rs` line below was re-read at f32b593f. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f321-f323-design-1` (called `DESIGN` below). Revision 3 ran in one `git archive 82d55a77` export at `/private/tmp/s961-f323-rev3-export` with its target at `/private/tmp/s961-f323-rev3-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. 82d55a77 and f32b593f have the same `document.rs`. Both paths were removed after the runs. Two probes were appended to `crates/rdocx/src/document.rs` as lib tests: `DESIGN/probes/probe_f323_rev2.rs` (layout legs, unchanged from revision 2) and `DESIGN/probes/probe_f323_rev3_memo.rs` (the D1 input). Logs: predecessor `DESIGN/logs/f323r3-base-run1.log`, prototype `f323r3-proto-run1.log`, mutants `f323r3-m1-normal-kept.log` to `f323r3-m7-owned-only-invalidate.log`, each with its `.sha256` and a verified restore against `f323r3-proto-document.sha256`, and controls `f323r3-base-controls.log` and `f323r3-proto-controls.log`. The prototype diff is `DESIGN/logs/f323r3-proto.diff`. Revision 1 and 2 logs (`f323-*`, `f323r2-*`) are kept as history. The F-X306 writer's RED evidence is `~/rdocx-temp-custody-20261112/s961-f306-impl-1/logs/022-red-base-rdocx.log`. The prototype is evidence only and is not a product change.

## INT decision, the unsavable memo is in scope

Recorded from the INT's message of 2026-11-13 routing design contract pass 2 (`DESIGN/F-X323-design-contract-pass-2.md`, D1), option one of the reviewer's two. Q-S961-INT-37 approved fixing stale state after an owned replacement in S96.1, and the backlog sentence (`docs/hld/14-development-backlog.md:9488`) asks to "Invalidate exactly the caches the replacement makes stale". The unsavable body edit memo is one of them. F-X323 therefore resets the memo at the two raw re-parse sites as well as clearing the two layout caches. The scope is not narrowed and no new F-ID is needed. The INT records the decision on canonical at approval.

## Problem

`Document` keeps two completed layout results and two reusable engines (`crates/rdocx/src/document.rs:8476-8483`): `layout_cache` (`:8477`), `normal_layout_engine` (`:8479`), `deterministic_layout_cache` (`:8481`) and `bundled_fallback_layout_engine` (`:8483`). `cached_layout` (`:30027-30050`) and `cached_deterministic_layout` (`:30081-30100`) return the cached `Arc` whenever one is present. It also keeps `unsavable_body_edit_cache` (`:8381`), the memo of the save failure a checked body edit must return, documented as "Cleared when the typed body or the saved main part changes" (`:8379-8380`). `unsavable_body_edit` (`:42508-42516`) returns the memo when present, and `refuse_unsavable_body_edit` (`:42606-42611`) through `preflight_checked_paragraph` (`:42614-42622`) and the binding's `refuse_unsavable_body_edit` (`crates/rdocx-py/src/document.rs:20261-20262`) act on it.

### The layout caches, owned route only

`Document::try_replace_all_expected_owned` (`:52685-52722`) is the consuming bridge of `try_replace_all_expected`. It calls `take_staged_commit_origin` (`:52695`, defined `:29317-29334`), which moves only the two engines into `StagedCommitOrigin` (`:8487-8492`). It then runs `replace_batch` (`:53495-53514`) on the consumed `self` in place and returns through `finish_staged_candidate` (`:29336-29360`), which swaps only the engines back. The pre-replacement layouts stay cached. The borrowing routes `replace_all` (`:52638-52646`) and `try_replace_all_expected` (`:52658-52683`) stage through `clone_for_staging` (`:27329-27403`), whose result holds `Mutex::new(None)` for both caches and both engines (`:27395-27398`), and are correct.

Observed on the predecessor (`DESIGN/logs/f323r3-base-run1.log`, `FX323R2` lines, the same values as `f323r2-base-run1.log`). A document holding `Tail two.` and `Second paragraph stays.`, primed with `unsavable_body_edit`, `layout_deterministic`, `cached_layout` and `layout_with_fonts_and_bundled_fallback(&[])`, then replaced with `("Tail two.", "Tail three.", Some(1))`. Slots are normal cache, deterministic cache, normal engine, bundled engine, unsavable memo:

| Leg | Route | Slots read directly after the replacement | Layout returned next |
|---|---|---|---|
| L1 | `try_replace_all_expected_owned` | `[true, true, true, true, false]` | Zero layout invocations. The same `Arc` as before the edit for both caches, not equal to a cold layout. The deterministic PDF equals the pre-edit PDF and neither the cold nor the reopened PDF |
| L2 | `replace_all` | `[false, false, true, true, false]` | Equal to a cold layout |
| L3 | `try_replace_text_at_owned` | Revision 1, `(false, false, true, true)` without the bundled engine | Equal to a cold layout |
| L4, L5 | `insert_picture_to_story_with_options_owned`, `..._and_inventory_owned` | Revision 1, `(false, false, true, true)` | Equal to a cold layout (L4) |

L3 to L5 are revision 1 observations (`DESIGN/logs/f323-base-run2.log`) on routes whose source has not changed since.

### The unsavable memo, every text replacement route

The flush clears the memo only when the typed model changed before it (`:32687-32690`). `replace_batch` flushes before its raw pass, and the raw pass `replace_in_xml_parts` (`:53978-54010`) then rewrites the main part and re-parses `self.document` (`:53997-54001`) without touching the memo. The regex twin `replace_regex_in_xml_parts` (`:53807-53840`) does the same at `:53831-53834`. A replacement that reaches only a main-part text box therefore changes the saved main part under a memo that still holds the old answer, on the owned route and on the borrowed literal and regex routes alike.

The reviewer's input, rebuilt in `probe_f323_rev3_memo.rs`: two body paragraphs that each declare `xmlns:q` as the Word namespace and hold a `q:fldSimple`, identical except for the VML text box text, `One` and `Two`, then a plain `Tail.` paragraph. The document is opened through `Document::from_package`, saved and reopened. After `("Two", "One")` the two nested namespace owners are identical, which makes them ambiguous (`:4522-4545`, error at `:4880-4885`). Observed on the predecessor (`f323r3-base-run1.log`, `FX323R3` lines), with `CANNOT` for "cannot identify retained `p` nested namespace owner after mutation":

| Leg | Memo after | Fresh compute | `preflight_checked_paragraph(None, "x")` | Save after `add_paragraph("x")` |
|---|---|---|---|---|
| C1, One/Two, primed, no replacement | `Some(None)` | `None` | `None` | `None` |
| C2, One/One, primed, no replacement | `Some(Some(CANNOT))` | `CANNOT` | `CANNOT` | `CANNOT` |
| Owned `("Two", "One", None)`, primed | `Some(None)` | `CANNOT` | `None` | `CANNOT` |
| `replace_all` `Two` to `One`, primed | `Some(None)` | `CANNOT` | `None` | `CANNOT` |
| `replace_regex("Two", "One")`, primed | `Some(None)` | `CANNOT` | `None` | `CANNOT` |
| C3, `replace_all`, unprimed | `None` | `CANNOT` | `CANNOT` | `CANNOT` |
| C4, owned, unprimed | `None` | `CANNOT` | `CANNOT` | `CANNOT` |
| C5, `replace_all` `Two` to `Three`, primed | `Some(None)` | `None` | `None` | `None` |
| C6, `replace_regex("Two", "Three")`, primed | `Some(None)` | `None` | `None` | `None` |

So after a successful replacement on any of the three routes, the preflight accepts an edit whose save then fails, and the same edit is refused when the memo was not primed. Every reopen of the replaced document refuses, as it should.

No binding reaches the stale layout caches. The only binding caller of the owned bridge, `dormant_replacements` (`crates/rdocx-py/src/document.rs:13146-13161`), passes `self.inner.clone_for_staging()` (`:13152`), which has no completed layout. `grep -rnE "(replace|picture)[a-z_]*_owned\(" crates/rdocx-wasm crates/rdocx-cli` finds nothing. By source, the stale memo does reach the bindings, because the Python replacement routes run `replace_batch` on a `clone_for_staging` candidate that carries the primed memo, and the binding's `refuse_unsavable_body_edit` reads it.

## Owned and consuming routes

Every route that consumes a `Document` and returns or publishes it, found by `grep -n "finish_staged_candidate\|take_staged_commit_origin"` and by searching every `fn` taking `self`, `Self` or `Document` by value in `crates/rdocx/src`. `take_staged_commit_origin` has exactly four callers (`:36198`, `:36241`, `:52202`, `:52695`). This sweep is for the layout caches. The memo cause is in the shared raw pass, so it is fixed at the two re-parse sites for every caller, borrowed or owned.

| Route | How the result gets its caches | Same cause | Evidence |
|---|---|---|---|
| `try_replace_all_expected_owned` (`:52685-52722`) | Edits the consumed document in place, no reopen | Yes, in scope | L1 |
| `try_replace_text_at_owned` (`:52054-52069`), `try_replace_text_at_selector_owned` (`:52071-52153`), `try_replace_text_in_cell_owned` (`:52155-52174`), `try_replace_text_in_story_cell_owned` (`:52176-52191`) | All reach `replace_scoped_owned` (`:52193-52224`), whose `replace_scoped_candidate` returns `reopen_prepared_staged_with_limits` (`:52520`). A reopen builds a new `Document` whose caches are `None` (`from_package_reusing` constructor, `:29965-29968`) | No | L3 |
| `insert_picture_to_story_with_options_owned` (`:36178-36218`), `insert_picture_to_story_with_options_and_inventory_owned` (`:36221-36266`) | `insert_picture_candidate` reopens (`:36420`) | No | L4, L5 |
| `reopen_prepared_staged` (`:30749`) and `reopen_staged` (`:30815`) | Build a new document | No | By source |
| `field.rs` `reopen_staged_document` (`:14095`), `comparison.rs` `reopen_staged` (`:7375`), `field.rs` `assemble_mail_merge_sections` (`:5298`) | Inputs come from `clone_for_staging` and every path reopens | No | By source |
| `html.rs` `from_html_in_document` (`:318`), `odt.rs` importer (`:3318`) | Start from `Document::new()` or a reopened `clone_for_staging` (`html.rs:971-975`) | No | By source |
| `commit_staged_mutation` (`:29362-29370`), the other `finish_staged_candidate` consumer | Candidates come from `clone_for_staging` or a reopen. The four non-test layout reads of a staging candidate all invalidate or reopen before commit: `update_layout_backed_fields` (`field.rs:3460-3485`, layout at `:3464`, invalidations at `field.rs:4402` and `document.rs:35183`), the TOC rebuild's numbering layout (`field.rs:3756`) and its page values `deterministic_toc_page_values(&provisional)` (`field.rs:3942`, reading `:14099-14100`), with reopens at `:3716`, `:3838`, `:3859`, `:3940` and `:3989` and the invalidate at `:3991`, and `rebuild_generated_tables` (`field.rs:28615-28683`, layout at `:28670`, reopen `:28680`). Four more by-value publishers reopen before commit: `content_control.rs:1845` `publish_candidate` (reopen `:1846-1848`), `content_control.rs:4362` `publish_form_document` (reopen `:4368`), `bibliography.rs:1899` `publish_source_collection` (reopen `:1903`) and `commit_template(&mut self, mut candidate: Self)` (`document.rs:53489-53492`), which calls `invalidate_layout` before `commit_staged_mutation` and whose caller reopens first (`template.rs:2912`, commit at `:2914`) | No | By source |
| `comments.rs:5250` `fx292_import_body` | Test helper | Not a route | None |

Only `try_replace_all_expected_owned` has the layout cause.

## Spec reference

- `docs/hld/03-architecture.md`, "Owned publication and causal paths", line 307, "Its cached answer is invalidated before mutable model access that clears layout, and when the main source changes.", and the consuming bridge paragraph at line 326, in particular "The bridge retains the real source package and invalidation flag and moves complete engine mutexes into temporary commit authority. Native commit and the bridge use the same signature and engine finalizer."
- `docs/hld/03-architecture.md`, "Immutable font base and retained cache ownership", from line 260, for the retained engine whose reuse must survive the fix.
- `docs/hld/14-development-backlog.md`, F-X323, lines 9480 to 9488.

## Approach

Only `crates/rdocx/src/document.rs` changes, at three sites. The prototype is `DESIGN/logs/f323r3-proto.diff`.

In `try_replace_all_expected_owned`, directly after `let mut origin = self.take_staged_commit_origin();` (`:52695`), the consumed document drops its two completed layouts:

```rust
        let mut origin = self.take_staged_commit_origin();
        // The consumed document is the candidate. As `clone_for_staging` does,
        // it drops the completed layouts. The reusable engines travel in `origin`.
        self.layout_cache
            .get_mut()
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .take();
        self.deterministic_layout_cache
            .get_mut()
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .take();
```

In `replace_in_xml_parts` (`:53997-54001`) and in `replace_regex_in_xml_parts` (`:53831-53834`), inside the existing `if changed && let Some(doc_xml) = ...` block, directly after `self.document = ...`:

```rust
            // The saved main part changed under the memo, as the flush rule says.
            self.unsavable_body_edit_cache = OnceLock::new();
```

The reset uses the same assignment the flush uses (`:32689`) and `invalidate_layout` uses (`:29984`). It runs only when the raw pass rewrote a part and re-parsed the main part, which is exactly when the saved main part can have changed under the memo. A later `unsavable_body_edit` computes the answer for the current part and model.

Policy of the fixed routes, per field:

| Field | `clone_for_staging` route | Owned route, fixed |
|---|---|---|
| `layout_cache`, `deterministic_layout_cache` | New empty mutex | Emptied in place at entry |
| `normal_layout_engine`, `bundled_fallback_layout_engine` | New empty mutex, then `commit_staged_mutation` swaps the live engines in | Moved to `origin` at entry, `finish_staged_candidate` swaps them back |
| `unsavable_body_edit_cache` | Copied (`:27343-27348`), then reset wherever the saved main part changes under it: by the flush when the typed model changed (`:32688-32690`) and by each raw re-parse | The same two resets, because both routes run the same `replace_batch` |
| Everything else | Cloned or shared | The consumed value |

The layout clear runs at entry, before the replacement loop, so it does not depend on which return path is taken. On `Ok(Ok(None))`, a count mismatch or an error the consumed document drops with `origin`, as before. A poisoned cache mutex is emptied through `PoisonError::into_inner`, the same handling `invalidate_layout` (`:29978-29993`) uses. No type, trait, generic, helper, module or file is added. No public signature changes.

### What the memo reset does not change

The reset makes the memo uncomputed. It never stores an answer. Every observation on the D1 input is either unchanged or moves to the fresh answer (`f323r3-proto-run1.log`):

- C1 to C6 keep their predecessor preflight and save outcomes exactly. The unprimed controls C3 and C4 still refuse with `CANNOT` at preflight and save. C5 and C6, where the boxes stay distinct, still accept at preflight and save. Only their memo field reads `None`, uncomputed, in place of `Some(None)`.
- The three primed `Two` to `One` legs now refuse at preflight with `CANNOT`, equal to the fresh compute and to the save.
- On the layout probe's text-box document the memo reads `None` after the replacement and equals a fresh compute (`FX323R2 memo text box` lines).

### Interaction with the retained engines

The F-X300 retained normal engine and the bundled fallback engine are reusable work, not results, and keep their path through `origin` unchanged. M3, which drops the normal engine, and M4, which drops the bundled engine, are each observed in the immediate slot read. Read order matters for the test. `cached_layout` recreates a missing normal engine through `get_or_insert_with` (`:30043`), so under M3 a normal-engine read taken after A2 reads `true` again (`f323r3-m3-drops-normal-engine.log`). `to_bytes` may install a reopened candidate with empty slots (`:30443-30456`, `*self = candidate`). The engine and cache slots are therefore read before any layout read or save.

### Interaction with F-X306

F-X306 is in progress on `work/f-x306-claude` (claimed at 2107127b, uncommitted worktree) and is expected to integrate after F-X301 and before F-X323 is claimed. Its plan section E (`.claude/plans/F-X306-design.md:160-180`) adds a third slot, `deterministic_layout_engine`, moved by `take_staged_commit_origin` and swapped by `finish_staged_candidate`, and threads it through every finish caller, including this function's `finish_staged_candidate` call (`:52714-52720`). F-X323 edits neither helper and adds lines only after `:52695` and inside the two raw re-parse blocks, so the diffs touch disjoint lines. Composition rules:

- F-X323 clears results only. With F-X306 present, the first `layout_deterministic` after an owned replacement reuses the retained deterministic engine, which F-X306's A306-2 already requires to equal a cold layout. F-X323's A1 equality against a cold layout then also exercises that warm path.
- Ordinary shipping source retains the deterministic engine. Only the F-X286 private overlay's DeterministicEngine omission endpoint, and NativeAll and PythonAll, keep that slot empty (`.claude/plans/F-X306-design.md:396-398`). F-X323 asserts no deterministic slot retention, because that retention is F-X306's A306-2 and the overlay may suppress it.
- F-X306's owned-route leg in `fx306_deterministic_engine_history_is_local` reads the engine slot, a tracked layout and caller-font layouts after the owned replacement, never the completed cache. No F-X306 test depends on the stale cache or on the memo.

### Interaction with F-X301

F-X301 is microscope-clean (pass 2, 0 defects, 0 smells), committed on `work/f-x301-claude` at bd166993 (composed onto 6283bf73), and is merging canonical into its worker. It integrates before F-X323 is claimed. Its `crates/rdocx/src/document.rs` changes are the `Arc` layout input payloads (hunks at `:54454`, `:55139`, `:55207`, `:55715`) and test additions, including `fx301_native_engines_start_cold_stay_separate_and_hold_replaced_bytes`, which reads `bundled_fallback_layout_engine` directly. None of its hunks is at or near `:52695`, `:53831` or `:53997`, and it changes neither staging helper nor the memo. Its retained media registry lives inside the engines, and the F-X286 amendment says that fact "moves with an Engine" (`.claude/plans/F-X286-design.md:399-434`). F-X323 carries the engines through `origin` unchanged, so the registry rides along unchanged. F-X323 adds no picture, and its legs compare `Debug` text and saved bytes, not `Arc` identity, so the `Arc` payloads change no expected value. F-X301's 158 inserted test lines near `:81126` shift the later test pins, which are re-pinned by content at claim.

### Semver

`try_replace_all_expected_owned` is `#[doc(hidden)] pub` in `rdocx` (published 0.17.0) and keeps its signature. Its result now returns the edited layout. `unsavable_body_edit` keeps its signature and now returns the current answer after a text-box replacement, so `preflight_checked_paragraph` refuses an edit whose save would fail. Both are patch-level fixes. No Python, WASM or CLI signature changes. By source, Python checked insertion after such a replacement now refuses up front instead of failing at save. No Python test is added, see Contract closure.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| An owned replacement returns no completed layout from before the edit | `Document::try_replace_all_expected_owned`, then `layout`, `layout_with_options` with system fonts, `layout_deterministic`, `to_pdf_deterministic` and every other reader of the two caches | The entry clear in this route, matching `clone_for_staging` | A held `Arc` from before, the result read after, a cold `clone_for_staging` of the result, a save and reopen of a staging clone, the borrowed `replace_all` |
| Both reusable engines survive | Same | `take_staged_commit_origin` and `finish_staged_candidate`, unchanged | Engine slots read directly after the replacement |
| A text replacement leaves no stale unsavable answer | `try_replace_all_expected_owned`, `replace_all`, `try_replace_all_expected`, `replace_regex`, `replace_all_regex`, `try_replace_all_regex_expected`, then `unsavable_body_edit`, `preflight_checked_paragraph` and the Python `refuse_unsavable_body_edit` | The reset in `replace_in_xml_parts` and `replace_regex_in_xml_parts` | Memo after, fresh compute, preflight, save after an edit, reopen |
| Counts, mismatch, refusal and saved bytes unchanged | Same | Unchanged replacement code | Existing `fx283_owned_replacement_keeps_order_counts_and_refusal` and every lib `replace` test |
| Other owned routes | Scoped replacement and picture insertion owned bridges | Reopen, unchanged | Existing owned transaction tests as controls |
| Excluded | WASM, CLI | No owned caller | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `try_replace_all_expected_owned(mut self, pairs: &[(&str, &str, Option<usize>)]) -> Result<std::result::Result<Option<(Self, Vec<usize>)>, ReplacementCountMismatch>>`, success | No completed layout from before the edit. The next accepted-view layout equals a cold layout, normal and deterministic. The normal and bundled engines are those of the consumed document. Signature unchanged | `document.rs:52685-52722`, `:27395-27398`, `:29317-29360` | A1 to A4 |
| Same, `Ok(Ok(None))`, mismatch, `Err` | Unchanged. The consumed document drops. The caller's document is untouched | `:52692-52713` | A5 (existing test) |
| `unsavable_body_edit(&self) -> Option<&str>` after any text replacement that rewrote and re-parsed the main part | Equals a fresh `compute_unsavable_body_edit`, so `preflight_checked_paragraph` refuses exactly when the save after the edit fails. A replacement that keeps the answer keeps the outcome | `:42508-42516`, `:42518-42550`, `:53831-53834`, `:53997-54001` | A8, A9 |
| Held layout `Arc` | Stays the old immutable result | `WordLayoutResult` behind `Arc` | A3, `Debug` snapshot before and after |
| Poisoned cache mutex | Emptied through `PoisonError::into_inner` | `:29978-29993` | By source, no new test |

## Dependency readiness

The backlog declares `**Depends on**: none` (`docs/hld/14-development-backlog.md:9484`). `docs/sprints/BACKLOG.md:905` and `docs/sprints/CURRENT_SPRINT.md:62` read `pending`. F-X300, whose retained normal engine this plan preserves, is `done` (`docs/sprints/BACKLOG.md:882`). F-X301 is `in-progress` (`docs/sprints/BACKLOG.md:883`), microscope-clean and integrates first. F-X306 is `in-progress` (`docs/sprints/BACKLOG.md:888`) and is expected to integrate after F-X301 and before the F-X323 claim. Neither is a declared dependency. Their composition rules are in Approach.

Re-pin at the claim Base by content, not by line number, because F-X301 and F-X306 will have moved lines: `try_replace_all_expected_owned` still reads `let mut origin = self.take_staged_commit_origin();` followed by the replacement loop on `self`, `take_staged_commit_origin` still moves only engines, `clone_for_staging` still resets both caches, and both raw re-parse blocks still assign `self.document` without touching the memo. Whichever of F-X301, F-X306 and F-X323 integrates later reruns `cargo test -p rdocx --lib fx301`, `cargo test -p rdocx --lib fx306` and the F-X323 tests on the integrated tree.

## Acceptance criteria

Layout fixture: one `Document::new()` with `add_paragraph("Tail two.")` and `add_paragraph("Second paragraph stays.")`, primed with `layout_deterministic()`, `cached_layout()` and `layout_with_fonts_and_bundled_fallback(&[])`, then consumed by `try_replace_all_expected_owned(&[("Tail two.", "Tail three.", Some(1))])`. Before the replacement the test keeps the `Debug` text of the primed deterministic and normal layouts and the primed deterministic PDF. Order after the replacement: first the slot read for A4 and the cache emptiness, then A1, then A2, then A3, whose reopen saves `result.clone_for_staging()`, and last A6, so no save can install a reopened candidate before a cache or engine leg is read. A layout is compared by its `Debug` text, as `transferred_warm_layout_equals_fresh_layout` (`document.rs:81940-81963`) does. "Cold" means the same call on `result.clone_for_staging()`.

Memo fixture: the D1 input as Problem gives it, built from `Document::new()` by replacing `/word/document.xml` and opening it with `Document::from_package`, then saved with `to_bytes` and reopened with `Document::from_bytes`. "Primed" means `unsavable_body_edit()` was called once before the replacement. For each leg the test records the memo state, a fresh `compute_unsavable_body_edit()`, the `preflight_checked_paragraph(None, "x")` error, the `to_bytes` error of a `clone_for_staging()` after `add_paragraph("x")`, and `unsavable_body_edit()` after a save and reopen of a staging clone.

Each test reduces its legs to `(name, String)` pairs and one `assert_eq!` compares the whole vector, so the predecessor shows every leg.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Layout fixture, deterministic | `layout_deterministic()` after the replacement differs from the primed layout and equals the cold layout. `LAYOUT_INVOCATIONS` counts exactly 1 for two consecutive reads after a reset, and the two reads return the same `Arc` | `layout_deterministic`, deterministic render | `fx323_owned_replacement_returns_the_current_layout` in `crates/rdocx/src/document.rs` | none |
| A2 | Layout fixture, normal | `cached_layout()` differs from the primed layout and equals the cold layout, with exactly 1 invocation | Normal-cache readers | Same test | none |
| A3 | Layout fixture | `to_pdf_deterministic()` equals the cold PDF and the PDF of `Document::from_bytes(&result.clone_for_staging().to_bytes())`, and differs from the primed PDF. The primed layout's `Debug` text is unchanged | Deterministic PDF, held result | Same test | none |
| A4 | Layout fixture, read first | Both result caches empty, and both the normal and the bundled engine slots `Some` | F-X300 retained engine, bundled fallback engine | Same test | none |
| A5 | Existing | Counts, mismatch, empty and no-change refusals and saved bytes against the borrowed route unchanged | Owned route | `fx283_owned_replacement_keeps_order_counts_and_refusal` (`document.rs:103371-103419`) | none |
| A6 | Layout fixture through `replace_all`, read last | Deterministic layout equal to the owned route's, saved bytes equal | Borrowed route as control | Same test | none |
| A7 | Existing controls | Unchanged | Other owned bridges, cache invalidation, memo users, every lib `replace` test | Test plan | Final gate |
| A8 | Memo fixture, primed, `("Two", "One")` through `try_replace_all_expected_owned(&[("Two", "One", None)])`, through `replace_all`, and through `replace_regex("Two", "One")` | Each returns count 1. Memo uncomputed. `preflight_checked_paragraph` refuses with "cannot identify retained `p` nested namespace owner after mutation", equal to the fresh compute and to the save after the edit. The reopen refuses the same | Owned, literal and regex replacement, preflight, Python refusal | `fx323_text_box_replacement_resets_the_unsavable_memo` in `crates/rdocx/src/document.rs`, directly after the layout test | none |
| A9 | Memo fixture controls C1 to C6 | Exactly the predecessor outcomes of Problem: C1, C5 and C6 accept at preflight and save, C2, C3 and C4 refuse at preflight and save with the same message. Only the memo field of C5 and C6 moves from `Some(None)` to uncomputed | Same | Same test | none |

Semantic predecessor RED: A1, A2 and A3, the cache half of A4, and the three A8 legs, observed in `f323r3-base-run1.log` (preflight `None` against save `CANNOT`). The engine half of A4, A5, A6, A7 and A9 are controls with the same outcome on both. Both tests use only items in scope at f32b593f, so they compile on the predecessor. If a control differs from its stated value on the predecessor, stop and revise this plan.

Backlog promises: the stale layout is fixed (A1 to A3), exactly the caches the replacement makes stale are invalidated, the two layout caches and the unsavable memo, as `clone_for_staging` and the flush rule already do elsewhere (Approach tables, A4 for what is kept, A8 and A9 for the memo), predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), harness unchanged (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Primed normal and deterministic caches, one successful pair | Both caches fresh, PDF fresh | Clearing only the deterministic cache (M1, observed A2 `0 false false`), clearing only the normal cache (M2, observed A1 `false false` and A3 `false false false`) |
| C2 | Both engines primed, slots read first | Both engines present | M3 (normal engine `false` in the immediate read) and M4 (bundled engine `false`) |
| C3 | Owned against borrowed route on one input | Equal layout and equal saved bytes | A fix that reorders or skips part of `replace_batch` |
| C4 | Cold against warm, reopened and held | Equal PDF to cold and reopened, held result unchanged | A partial cache, a pre-flush model or a mutated held result |
| C5 | No change, mismatch, empty pairs | Unchanged refusals | A clear that publishes anything on a refusal path |
| C6 | Memo primed, literal raw pass, owned and borrowed | Preflight equals save | Reset only in the regex route (M5, observed owned and `replace_all` preflight `None` against save `CANNOT`, regex agreeing) |
| C7 | Memo primed, regex raw pass | Preflight equals save | Reset only in the literal route (M6, observed regex preflight `None` against save `CANNOT`, the other two agreeing) |
| C8 | Memo primed, all three routes | Preflight equals save on every route | An owned-only reset through `self.invalidate_layout()` at entry with no raw-site reset (M7, observed owned agreeing, `replace_all` and `replace_regex` preflight `None` against save `CANNOT`) |
| C9 | Memo unprimed, and primed with boxes kept distinct | Predecessor outcomes unchanged | A reset that stores an answer, or one that refuses an already-savable edit |

Omitted axes: tracked-view layouts are uncached (`layout_for_options`, `:30152-30171`). The caller-font layouts return owned results and cache nothing (`:30118-30129`). Header, footer and note replacements reach the same raw passes. A raw pass that rewrites only a header still re-parses the main part when anything changed, so it resets the memo, which is conservative and costs one recomputation. Python, WASM and CLI reach the stale memo only through these Native routes.

## Rejected alternatives

- Clear the layout caches in `take_staged_commit_origin` for every owned route. The three other owned routes reopen and already return empty caches (L3 to L5), so the broader edit changes no observable output and widens a helper that F-X306 is also editing.
- Clear them in `finish_staged_candidate`. That would also empty a candidate's cache that `commit_staged_mutation` publishes after a deliberate post-edit layout.
- Call `self.invalidate_layout()` in the owned route for both kinds of cache. It resets the memo only on the owned route and only at entry, before the raw pass rewrites the main part. The borrowed literal and regex routes keep the stale answer, as M7 shows. The memo cause is in the shared raw pass, so the reset belongs there.
- Reset the memo only when `self.document` changes value. The memo also reads the main-part bytes, and the D1 input changes the part with a model that now has two identical owners. Comparing models would cost a deep comparison for no saving.
- Register the memo as a new F-ID. Declined by the INT decision, because the backlog sentence already covers it.
- Run the owned route through `clone_for_staging`. It defeats the purpose of the consuming bridge, which avoids a second model copy (`docs/hld/03-architecture.md:326`).

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `fx323_owned_replacement_returns_the_current_layout` and `fx323_text_box_replacement_resets_the_unsavable_memo` in `crates/rdocx/src/document.rs`, top-level `#[cfg(test)] #[test] fn`s directly after `fx283_owned_replacement_keeps_order_counts_and_refusal` (`:103371-103419`). The first reads the four layout slots and `LAYOUT_INVOCATIONS` (`:8665-8668`) in module scope, in the order of the Acceptance fixture. The second reads `unsavable_body_edit_cache` and `compute_unsavable_body_edit` in module scope. One `assert_eq!` each over the leg vector | A1 to A4, A6, A8, A9 |
| local scoped | regression | Predecessor: export the claim Base with only the new tests added, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --lib fx323_ -- --nocapture` | RED at both equalities: A1 to A3, the A4 cache half and the three A8 legs |
| local scoped | regression | Fixed source, same command | GREEN |
| local scoped | regression | Mutants on the fixed source, each recorded with its sha256 and a verified restore. M1 delete the `layout_cache` clear. M2 delete the `deterministic_layout_cache` clear. M3 add `origin.normal_engine = Mutex::new(None);` after the clears. M4 add `origin.bundled_engine = Mutex::new(None);` after the clears. M5 delete the reset in `replace_in_xml_parts`. M6 delete the reset in `replace_regex_in_xml_parts`. M7 delete both resets and add `self.invalidate_layout();` before the layout clears | M1 RED in at least A2. M2 in at least A1 and A3. M3 and M4 in at least A4. M5 in at least the owned and `replace_all` A8 legs. M6 in at least the regex A8 leg. M7 in at least the `replace_all` and regex A8 legs. All seven observed on the design prototype. M1 to M4 leave all nine memo legs agreeing, and M5 to M7 leave every layout leg GREEN |
| local scoped | regression | Existing controls on predecessor and fixed: `cargo test -p rdocx --lib -- fx283_owned owned_transaction owned_picture_transaction cached_layout transferred_warm_layout redaction_failure_is_atomic issue425_ordered_field_guards_reject_unwitnessed_facts final_gate_namespace_preflight issue407_plain_removal empty_namespace_owner_proof positive_namespace_owner_spans replace` | Unchanged. 58 tests passed on both with the same per-test outcomes (`f323r3-base-controls.log`, `f323r3-proto-controls.log`). Two of them are the appended design probes, whose names contain `replacement`, so 56 are existing tests: the 12 named in revision 2, the four namespace-owner and memo tests and every other lib test whose name contains `replace` |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass |
| local scoped | regression | The memo consumer `cargo test -p rdocx --test integration_test checked_body_insertions_refuse_unsavable_namespace_owners_atomically` on predecessor and fixed | Pass on both (`f323r3-integration-unsavable.log`) |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/03-architecture.md`, "Owned publication and causal paths", line 307: "Its cached answer is invalidated before mutable model access that clears layout, and when the main source changes." becomes "Its cached answer is invalidated before mutable model access that clears layout, and when the main source changes, including a text replacement that rewrites the main part and re-parses it."
- Same section, line 326: after "Native commit and the bridge use the same signature and engine finalizer." add "The batch replacement bridge edits the consumed document in place rather than reopening it, so it first drops the completed normal and deterministic layouts, as `clone_for_staging` does, and only the reusable engines carry across."
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- **Cached read facts or projections** (`.claude/commands/design.md`, Contract closure pass): two cached projections. The layout caches' source facts are the typed model and package, their preparation boundary is `cached_layout` and `cached_deterministic_layout`, and the route inventory names every publisher. The memo's source facts are the main-part bytes, the namespace frame and the typed model, its preparation boundary is `unsavable_body_edit`, and its publishers are every assignment to the main part or `self.document` outside a reopen. The flush and the two raw re-parse sites are the only in-place ones on the replacement routes (reviewer's sweep, pass 2, What holds). Held, fresh, native and reopened observations are A3, A1, A6 and A3 for layout, and the memo, fresh compute, save and reopen columns of A8 and A9.
- **Public API of a published crate**: no item added and no signature changed, behaviour as Semver records. Final `/verify --full` step 10 already in the sprint union.
- Not triggered: no parser or serializer, unit, layout rule, crate edge, trait, generic, module, file, flag or binding.

## Hash harness

Unchanged. `scripts/hash_harness.py` runs `crates/rdocx/examples/generate_all_samples.rs`, which calls `replace_all` (`generate_all_samples.rs:557`) and never the owned bridge. The memo reset changes no output bytes, because the memo is consulted only by refusal checks, and the sample's replacement reaches no ambiguous nested owner.

## Implementation checklist

- [x] Re-pin the claim Base by content as Dependency readiness states, after F-X301 and F-X306 integrate
- [x] Predecessor RED with only the two new tests, own target, failure legs recorded
- [x] Product: the two layout clears and the two memo resets, as Approach shows
- [x] GREEN on the fixed source, then M1 to M7 with sha256 and restore
- [x] Existing controls on predecessor and fixed, the integrated-later rerun of `fx301` and `fx306`, exits and counts from the runs
- [x] HLD 03 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X323, return the current layout after an owned text replacement`, with `Tests,` and `Harness, unchanged` trailer lines, and a body line for the memo reset

## Contract closure

Every promised operation has an entry point and an A-ID: the stale layout is fixed for both caches and the PDF (A1 to A3), both engines are kept (A4), refusals and bytes are unchanged (A5), the borrowed route agrees (A6), the memo gives the current answer after every text replacement route that rewrites the main part (A8), and already-correct outcomes keep their predecessor values (A9). The public operations are the existing doc-hidden owned bridge and the existing `unsavable_body_edit` consumers, whose signatures are unchanged. The Python refusal reaches the memo only through the Native routes A8 exercises, so no separate binding test is added, and the full Python suite runs at the final gate. Both cached projections have their source facts, preparation boundary and publishers named. The INT decision that puts the memo in scope is recorded once. The read order that keeps A4 discriminating is stated once. No XML placement, numeric conversion or performance budget is involved. The F-X301 and F-X306 composition rules are stated once each. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| D1 routing (contract pass 2) | F-X323 A8, A9, M5 to M7, HLD 03 | Option one, fold the memo reset at the raw re-parse sites into F-X323, or option two, a new F-ID | Answered by the INT on 2026-11-13 in its message routing pass 2: option one, under Q-S961-INT-37 and the backlog sentence. The INT records it on canonical at approval |

## INT approval, 2026-11-13

The claude INT approves revision 3 (sha256 a76c4880) after design contract passes 1 to 3, the last with 0 defects, 0 smells and 5 nitpicks (`.claude/reviews/F-X323-design-contract-pass-3.md`, sha256 584a2f12). The D1 routing, which folds the memo reset at the two raw re-parse sites into F-X323, is recorded on canonical at d6fe39bc in `docs/sprints/CURRENT_SPRINT.md`, so this plan's "records it at approval" lines refer to that commit. The registered title stays, because the backlog sentence already covers every cache the replacement makes stale. The pass 3 nitpicks are left for the implementer: N1, rename either the memo fixture legs C1 to C6 or the Test matrix cases C1 to C6. N3, `try_replace_all_regex_expected` reopens and is never stale, so expect no RED there. N4, the HLD 03 clause also covers a header-only text box replacement. N5, the `:81126` hunk inserts 155 lines and 158 is the cumulative shift. Pass 3 also confirmed the reset fixes `replace_text`, `try_replace_text`, `try_replace_all_expected`, `replace_all_regex` and an owned batch whose second pair finds nothing. Claim follows the F-X301 and F-X306 integrations, re-pinned by content.

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f323-impl-1`, and the worker ticked them in its behaviour commit. Predecessor RED and fixed GREEN held on every A-ID leg, including A8 on the owned, `replace_all` and `replace_regex` routes, and M1 to M7 ran in place against a saved fixed file with a verified restore. Microscope pass 1 ended at 0 defects and 0 smells, accepted the four deviations and added reviewer mutants M8 to M10. Its nitpicks are recorded as AS_BUILT notes: A6 is split into a RED to GREEN layout leg and a bytes control, not a same-on-both control as line 206 says, and `replace_regex_compiled_checked` is a third raw re-parse without a memo reset, unobservable today because its only caller reopens.

## Local provider checkpoint, 2026-11-13

The claude INT records the scoped local gate as passed at integration. No S96.1 story names F-X323 as a dependency, so this checkpoint only closes the story locally under the run-sprint route. It actually passed predecessor RED and fixed GREEN on every A-ID leg, mutants M1 to M7, the plan's control filter with equal per-test outcomes, the F-X301, F-X306 and memo consumer controls, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope pass 1 at 0 defects and 0 smells. The source is integrated at `3d721d96`, the squash of the reviewed worker head `9de7fc92`. Every final sprint obligation stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
