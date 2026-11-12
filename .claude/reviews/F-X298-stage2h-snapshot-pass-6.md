# F-X298, stage2h-snapshot, pass 6

**Reviewed**: frozen snapshot `/private/tmp/s961-f298-stage2h-snapshot-1`.
- WORKTREE_AT_SNAPSHOT.patch and STAGE2H_WORKTREE.patch are both sha256 7f441259e09cfbef96bde577106d80ddf312f1a4edbdf0667de6157193c1b023 against Base d6219d76 (35 files, 11115 insertions, 5257 deletions).
- STAGE2G_WORKTREE.patch is 980293f8, the pass 5 input.
- The worker plan copy F-X298-design.md is 8324f137 (unchanged), F-X298-progress.md 5641c766, RUNS.json 14b82bca, STAGE2H_FINAL_SHA256 47acba54. Every SNAPSHOT.sha256 entry matches.
- The canonical plan was read at b201c1c0 with `git show`.
- The stage 2h tree was rebuilt in the session scratchpad from Base plus the patch, for reading only. It matches every STAGE2H_FINAL_SHA256 entry.
- The stage 2g to 2h delta is 464 diff lines: rdocx comparison.rs, HLD 03 and HLD 12.
- Line numbers are stage 2h tree lines. No cargo was run.

**Reviewer**: claude independent microscope subagent (same reviewer as passes 3 to 5)
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Prior findings status

| ID | Pass 5 class | Status now |
|---|---|---|
| S9, inspection copy and plan record of the exceptions | Smell | Closed |
| All earlier IDs (D1 to D5, S1 to S7, N1 to N10) | closed | Still closed |

**S9, the conversion is equivalent to the old walk.** The old `guard_source_body` made `inspection = cleaned.clone()`. It then ran `state.body(original, Arc::make_mut(projected))` on every slot, and installed the copy only under `ignore_formatting`. The new code (`crates/rdocx/src/comparison.rs:9472` to `9527`, the copy is built at 9483) replaces that as follows.

1. **Observations are identical and in the same order.**
   - Observations are pushed only in `run`: `self.fields` at 9322 and `self.hosts` at 9379 and 9402.
   - The observing walk (`observe: true`, target `None`) visits the same originals in the same order: controls and runs per boundary, then hyperlinks. `None` cell and control branches (9076 and 9104) iterate the original children that the old `zip` reached. The copy is a structural clone, so the old `zip` never truncated.
   - The old code read the copy in only three places, all writes:
     - hyperlink ids at old 8977
     - the raw host clear at old 9279
     - typed host emptying at old 9300
   - So the observing walk computes `host`, `selected`, field keys and identities exactly as before.
   - The apply walk (`observe: false`) returns from `run` before any observation or `host` call (9242 to 9262). `paragraph`, `table`, `row`, `cell` and `control` push nothing themselves.

2. **The first error is unchanged.**
   - The error sources stay in the old order: `host`, field identity and `normalize_relationship_id`.
   - The hyperlink id is normalized on a clone of the original id (8994 to 9008). `cleaned` is `model.clone()` changed only by `normalize_drawing_relationships`, which visits drawings, so the copy's hyperlink ids equal the original's. The value and the first error are therefore the same.
   - The apply walk reruns only `normalize_relationship_id` on ids that already succeeded in the observing walk, so it cannot fail first.
   - The old "clone changed kind" errors were unreachable for a structural clone. They are still checked on the apply walk.

3. **The second pass applies exactly the old writes.** `writes` is set exactly when an old write would change the copy:
   - **Normalized hyperlink id:** set when it differs from the original id.
   - **Raw host clear:** set when the original raw record is non-empty. The copy's run `extra_xml` equals the original's, so clearing an empty record changed nothing before either.
   - **Typed host:** always set, because the host is reached only when the shape holds a text body or text. That guard is unchanged at 9390.

   `host_writes` replays the same `(typed, local)` targets, which were recorded only after `host` returned an identity. The apply walk runs immediately after the slot's observation, and its run keys are original addresses inside one freshly parsed comparison model. The `else if let` at 9250 replaces the old `unreachable!()` for a structural clone.

4. **Nothing else reads the copy when `ignore_formatting` is false.**
   - The only use of `inspection` after the loop is `if let Some(inspection) = inspection { cleaned = inspection }` (9525), the old `if options.ignore_formatting` install.
   - The later `project_source_body(&cleaned, ..)` therefore sees the same value in both modes.

**Controls.** `fx298_guard_inspection_copies_only_written_slots` (comparison.rs:25952) discriminates:
- RED in run 292, on stage 2g production with only the control added: `3` copies in every leg.
- GREEN in run 300: `[0, 0, 0, 1]`.

The text-box host replay path is not in the new control. It is exercised under `ignore_formatting` by the existing `issue425_*` comparison tests, for example `issue425_paired_typed_drawing_textbox_formatting_policy` and `issue425_mixed_textbox_projection_keeps_unchanged_lexical_owners`. Focused run 301 passes all of those (83 pass), with the only failure being Base `issue430_body_reference_split`.

**Plan and HLD.**
- Canonical INT clarification 1 at b201c1c0 records the fragment walk exception against plan lines 184 to 189 with the measured evidence. It also states that the comparison inspection copy is not an exception.
- HLD 03 lines 124 to 147 now name one recorded exception, the fragment bodies, citing that clarification. They describe the guard as observing without a copy and detaching only rewritten slots. Both match the source and the clarification.
- HLD 12 lines 150 to 156 name the new control accurately.

**Runs 300 to 306.**
- All carry sha256_before and sha256_after equal to STAGE2H_FINAL_SHA256.
- Named set 33 of 33 (300). Strict clippy passes (299).
- rdocx-layout fails only issue424 (303), which separately built run 291 attributes to Base.
- Runs 304, 305 and 306 fail exactly the 2, 7 and 8 tests that Base runs 170, 171 and 172 fail.

You asked about the two comparison failures. Both are among the 17 genuine Base failures:
- `comparison::tests::issue430_body_reference_split_keeps_unique_ids_and_exact_surrounding_payload` is one of the 2 lib failures of Base run 170. It fails in runs 294, 301 and 304.
- `compare_producer_noise::the_space_flag_is_content_only_at_a_text_edge` is one of the 7 regression_test failures of Base run 171. It fails in runs 302 and 305.

## Defects

None.

## Smells

None.

## Nitpicks

- N11. The worker plan copy and the canonical plan now diverge in the same place, and the snapshot is not self-consistent about it.
  - **Worker side:** the worker patch still appends two worker-local sections after line 403 of the plan: "INT engineering clarification, 2026-11-12, root Arc sequencing" and "... inapplicable alias namespacing" (`.claude/plans/F-X298-design.md:405` and `419` in the worker tree, 8324f137).
  - **Canonical side:** b201c1c0 appends "INT clarification 1" at the same place, and the canonical plan has neither earlier section.
  - **Inconsistency:** HLD 03 line 141 cites "INT clarification 1 of the F-X298 plan", a heading that does not exist in the worker tree's plan.
  - **Integration:** `/integrate-feature` should surface this as a plan conflict. Merging must keep all three clarifications, and the numbering should be settled so the HLD citation resolves. The progress file discloses that the worker copy was left unedited (`F-X298-progress.md:815`).

## Not found

- **Correctness:**
  - No change to the comparison guard's observations, identities, metadata order, first error or final `cleaned` value.
  - No other stage 2h change touches production code.
- **Panics:** none new. The replay indexes `extra_xml[local]` and `content[local]` only at positions recorded from the same structure.
- **ooxml:** no serializer, parser or child-order change.
- **Structure:**
  - `Option<&mut T>` targets plus an `observe` flag keep one projection body for both walks, rather than a duplicated read-only twin.
  - No new trait, generic, module or file.
- **Prose:** no em-dash or semicolon was found in the stage 2h HLD text. Runs 295 and 296 report 0 violations.

## Not completed

- No cargo was run. Equivalence of the comparison guard is established from source and from recorded runs 292, 300 and 301 to 306.
- Stage 3, the F286 memory comparison and the final gates are out of scope.
