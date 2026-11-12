# F-X289, overlay-namespace-contract, pass 5

**Reviewed**: `/private/tmp/s961-f289-overlay-namespace-proposal-1/A17_CORRECTION.md`, sha256 `5f97382d1fb8cf556a2ca41563503742077f5078dbee7af2c897b608c54a3de0`, against the adopted revision 4 in canonical `.claude/plans/F-X289-design.md` at a8c85ef8 (lines 593-724).

Evidence read in `/private/tmp/s961-f289-overlay-fix-1`:
- `CONTROLS.json`
- `OVERLAY_BEHAVIOR.patch`, sha256 recomputed as `7e3698b3...bf9`, which equals its `.sha256` file and the value in CONTROLS.json
- `field.rs.prerepair-with-tests`, sha256 recomputed as `bef4f50c...59d5`, with A15 to A18 at lines 24322-24609
- `runs/RUNS.json` and `runs/005-prerepair-A15-A18-final.stdout`
- `throwaway-runs/RUNS.json` and `throwaway-runs/001-postrepair-issue289-final.stdout`
- `throwaway-1/crates/rdocx/src/field.rs`
- `THROWAWAY_PROVENANCE.txt`
- `hld-draft/HLD_DRAFT.patch`

I also read the worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x289-codex` `crates/rdocx/src/field.rs`, whose current sha256 is `bef4f50c...59d5`. The only computation was read-only hashing, a file diff and reading. No cargo or test was run.

**Reviewer**: claude independent contract reviewer subagent
**Verdict**: 0 defects, 1 smell, 2 nitpicks

## Reviewer correction to pass 2 and pass 3

Pass 2 D2 stated that A17 "is GREEN on the current source for every implementation", and pass 3 accepted A17 as a GREEN-before-and-after stability control. That was wrong for bytes. The pass 2 analysis proved only that `keep_end_root` topology cannot change on a same-input repeat. It did not trace the stops inside the root that 13085 inserts. On a repeat, that root is an existing tabs child, so `toc_overlay_entry_properties` takes field.rs:13114-13120 and the stops are re-closed by `toc_overlay_tab_particles` (field.rs:13219-13237). This is the same mechanism the A15 shell already showed (2326 to 2468). Pass 1 S1 repeated the diagnosis's claim that the inserted root is "retained verbatim later", which is true of its tags and false of its stops. Revision 4 inherited that error from these reviews, not from its author.

## Is the observed RED genuine, and is the stated cause correct

Yes.
- The A17 test (`field.rs.prerepair-with-tests:24548-24575`) builds a one-entry spacing shell, asserts exactly one inserted `<w:tabs xmlns:w=...>` after rebuild 1, then requires rebuild 2 and reopen-then-rebuild to be byte identical.
- Pre-repair run 005 (field.rs `bef4f50c`, document.rs `5a544b66`, exit 101, stdout digest matches RUNS.json) prints `rebuild_1=1363 rebuild_2=1434 reopened=1434`. The difference is 71 bytes, exactly one ` xmlns:w="..."` attribute on the single overlaid stop.
- Post-repair throwaway run 001 (field.rs `3e990047`, same document.rs, test_core.py and regression_test.rs digests, exit 0) prints `1363` three times.

The one entry makes the span `single`, so field.rs:12596-12598, 12655 and 13116 are the only path. The cause stated in the correction (the stop inside the first-rebuild inserted root reaching 13116 on repeat) is the actual cause.

## Does the keep_end_root conclusion still hold

Yes. The A17 document is single-paragraph after rebuild 1, so `keep_end_root` (field.rs:12638-12643, guarded by `!single`) is never evaluated, and the RED is purely a stop-byte delta. Pre and post A17 lengths differ only by the stop declaration. The repair does not touch scan classification. The reasons in revision 4 for no exemption change all still hold:
- the topology cannot change on a same-input repeat
- an exemption change would reclassify author-written `<w:tabs xmlns:w=...>`
- the changed-source case stays out of scope

So "no exemption change" remains right.

## Patch sanity

`OVERLAY_BEHAVIOR.patch` changes only `toc_overlay_tab_particles`:
- It binds `declared` to an empty map when `old.namespaces.get("w")` equals `W_NS`, and otherwise to the unchanged `canonical` map.
- It passes `declared` instead of `canonical` to `toc_close_fragment_namespaces` (worker field.rs:13224-13237).
- `canonical` has no later use in that function, so moving it is sound.
- An empty map is an identity in `xml_fragment_with_namespaces` (field.rs:8729-8746).
- The shared helpers, the scan exemption (field.rs:12874-12893) and every other caller are untouched.

A diff of `throwaway-1/crates/rdocx/src/field.rs` against `field.rs.prerepair-with-tests` shows exactly those hunks and nothing else. That pre-repair file is byte-identical to the current worker field.rs. The patch implements exactly the adopted rule.

## Consistency of the other evidence with revision 4

- **A16.** Pre-repair verdicts are a GREEN, b RED, c GREEN, d GREEN. That is consistent with "RED where exercising the defect". Fixtures (a), (c) and (d) expect a declaration, which the pre-repair closure already emits, so they guard against over-eager fixes rather than reproduce the defect. Fixture (b) expects omission, so it is the reproducing case. Post-repair all four are GREEN, and the printed outputs show (b) now omits while (a), (c) and (d) still declare. Each fixture also asserts unchanged retained tags and zero unresolved `w:tab` (`field.rs.prerepair-with-tests:24506-24536`). The two named wrong implementations are still rejected:
  - Filtering against the pPr `bindings` omits in (a) and declares in (b).
  - A URI-only rule omits in (c) and (d).
- **A18.** The pinned values 2326 / `5fb3151f...2122` and 1363 / `927ac4f1...d7f1` are GREEN at pre-repair `bef4f50c` (run 005) and at post-repair `3e990047` (throwaway run 001). The 2326 length equals the A15 shell's first rebuild pre and post, and the diagnosis canonical shell rebuild 1 (`/private/tmp/s961-f289-diag-repeat-1/runs/canon.log:945`). The 1363 length equals A17 rebuild 1 pre and post. They were first printed during capture runs 001 and 002 at intermediate test-module states (exit 101), and are confirmed by the final pre-repair run. Adding a one-entry shell to A18 is within the adopted "spacing-only shell" row.
- **A15.** Pre RED (shell 2468, Word-style 1831 and 1927 with 2 decorated stops), post GREEN (shell 2326 four times, Word-style 1689 and 1785). The 142-byte Word-style delta in revision 4 is confirmed.

## Defects

None.

## Smells

### S7. Correction 1 targets the wrong paragraph, and the sentence that actually claims repeat stability is not named

Correction 1 amends "the disposition paragraph" that "keeps its decision that no exemption change is made". That is the D2 paragraph (plan at a8c85ef8, lines 635-648). The D2 paragraph makes a topology claim ("Repeat rebuilds of the same document therefore cannot change this topology"), and that claim remains true. The false byte claim sits in the preceding S1/N5 disposition paragraph (lines 627-633). It groups "the whole roots inserted at 13085 (a tabs root)" with roots that "are inserted once and then retained, so each is repeat-stable". The tags of the inserted tabs root are retained, but its stops are re-overlaid at 13116 on every later rebuild. Before the repair that overlay is not repeat-stable. After the repair it is, and only because of the adopted rule. Correction 1 should replace that sentence explicitly. For example, it could say that the 13085 tabs root keeps its tags and full closure, while its stops are re-overlaid at 13116 on later rebuilds and are covered by the scope-aware rule. The same sentence makes the same claim for 13093 (whole properties). When a reused entry paragraph has no pPr, field.rs:13090-13094 inserts the whole generated pPr, including its `<w:tabs><w:tab .../></w:tabs>`. On the next rebuild that pPr exists with a tabs child, so its stops also go through 13116. The repaired rule covers this case too, because the inserted pPr declares `w`. The replacement sentence should cover both inserted roots. As written, an implementer applying corrections 1 to 3 literally leaves the false sentence in the plan. The HLD draft line "Whole inserted roots and moved roots keep their full namespace closure" (`hld-draft/HLD_DRAFT.patch:14-15`) is accurate and needs no change.

## Nitpicks

### N9. The A17 rejected-implementation cell should keep its original rejection beside the new one

Correction 2 makes A17 a defect control "rejecting the current redundant closure on a one-entry repeat". The original cell's rejection, "any repair that reclassifies or rewrites the inserted tabs root on repeat", is still observable. The test asserts the single inserted opening (`field.rs.prerepair-with-tests:24560-24566`) and whole-document identity. Keep both so the row still guards the root tags, not only the stop.

### N10. Run provenance has one stale record, and the observations predate a formatting change

`THROWAWAY_PROVENANCE.txt` lists field.rs `7c518da7`. The decisive post-repair runs actually used `3e990047`, according to `throwaway-runs/RUNS.json` entries 1 to 5 and the diff above. The provenance file reflects an earlier tree state. `RUNS.json` is the authoritative record and is consistent.

Separately, the worker's document.rs moved from `5a544b66` to `9df7fed9` through rustfmt after the A15 to A18 runs (`runs/RUNS.json` entries 12 to 16). The pre/post pair is internally consistent, since both runs used `5a544b66`. The final implementation evidence must still be rerun at the committed source, as the workflow requires anyway.

## Not found

- The correction is otherwise complete and minimal. Corrections 2 and 3 update every other place where revision 4 depends on A17 being GREEN before:
  - the A17 row purpose
  - the "A17 and A18 must be GREEN before and after" sentence (plan:697)
  - the expected delta, where the one-entry next-rebuild loss of one 71-byte declaration is an instance of the general per-stop rule at plan:705-708
- "No scan classification or topology changes" (plan:710-711) remains true.
- The hash expectation, A15, A16, A18, the exact-four references, the carriers, the HLD placement, the riders and the worker acknowledgment need no change from this evidence.
