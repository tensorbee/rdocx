# F-X299, old-baseline-source-transport, pass 3

**Reviewed**: Affected delta after pass 2.

- **Source.** /private/tmp/s961-f299-claude-baseline-1/FIXTURE2.patch replaces 1 line with 16 lines in crates/rpptx/src/lib.rs.
  - A fresh `diff` of before-fixture2-lib.rs against the worker file shows exactly that hunk.
  - before-fixture2-lib.rs hashes to ab7ffb78, the lib.rs row of SOURCE_MAP.pre-fixture2.json.
- **Source maps.** SOURCE_MAP.pre-fixture2.json is 47082682, and SOURCE_MAP.json is 0ded8b4f1c7264cccebbd86bf072ad40c0912361ce47dc3cf50ba82634f10c08.
  - Both hold 4647 rows with the same keys.
  - Only crates/rpptx/src/lib.rs differs between them.
  - Every current worker file matches the new map.
- **Controller.** /private/tmp/s961-f299-claude-baseline-1/run-old-baseline.py has SHA256 1f4f700eeb51b14ff5a3e460c5c993d2109bcb6be84143461dfd221c8925ac7d as read.
  - run-old-baseline.pass2.py hashes to 5b65b9c4, the pass 2 input.
  - The diff between them is only line 52, the map pin. That matches PASS2_TO_PASS3.diff.
- **Format check.** format-check-3.out is 0 bytes, and format-check-3.exit reads "fmt-check exit 0".

**Reviewer**: claude independent source and transport reviewer subagent
**Verdict**: 0 defects, 0 smells, 4 nitpicks

I ran no cargo, rustc, rustfmt, controller or product code.

## Defects

None found. D1 is resolved, as described under Not found.

## Smells

None found.

## Nitpicks

- N1 (retained). `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/rpptx/src/lib.rs:1333`. `FX299_FORCE_OLD_IMPORT_MAX` is still referenced only by a test gated on `debug_assertions` and `default-template`. A release or no-default-features test build would warn that it is never used.
- N2 (retained). `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/oxml-opc/src/package.rs:1892`. The `is_as_read` comparisons and counter scans are still uncounted. The matching GREEN observation needs them.
- N3 (retained, narrowed). `/private/tmp/s961-f299-claude-baseline-1/format-check-3.exit:1`. The file is a free-text claim, "fmt-check exit 0", with no PID or argv beside it. The empty output is consistent with a passing `--check`.
- N5 (new). `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/rpptx/src/lib.rs:32733`. The control is sound for the old baseline, but it proves less than its message suggests.
  - **Refusal point.** The refusal now fires in `picture_dimensions` at lib.rs:21623-21626. That is called at lib.rs:12743, before `append_picture` clones the package or media store or inserts media (lib.rs:12746-12747).
  - **Untested route.** No late refusal on the "actual staged path" (message at lib.rs:32743) is exercised. So a future copy-on-write slip, where the live `Arc<OpcPackage>` or `Arc<MediaStore>` is made mutable before a later refusal, is not reachable from this fixture.
  - **Dropped checks.** The value comparison at lib.rs:32747-32760 also no longer looks at `media_store`, the `parsed` baseline identity, or layout and master record identity, all of which the dropped helper checked. The plan's A1 late-invalid-picture control (`ppt_metadata_cow_keeps_failed_candidate_isolated`) still owes those observations.

## Not found

**D1 resolved: full trace of `fx299_existing_fallbacks_keep_refusals_and_noop_source` on old code, lib.rs:32704-32766.**

1. **Subject builder** (lib.rs:32457-32471).
   - `Presentation::new`, `add_slide(6)` and the deck-level junk PNG `add_picture` with both sizes `Some` succeed. The early return at lib.rs:21620 means no sniff runs.
   - `Presentation::from_bytes(&deck.to_bytes())` then succeeds.
   - The `issue403_deck` builder at lib.rs:35933-35995 makes the same calls and unwraps the same round trip.
   - The `debug_assert!(save_invariants_preserved())` in `to_bytes` (lib.rs:4375-4379) therefore holds for a deck carrying junk PNG media.
2. **`held` and `saved`.** These are a plain clone and the first `to_bytes`.
3. **`try_replace_text("absent F299", "changed")` returns `Ok(0)`.**
   - The placeholder is not empty (lib.rs:26644-26652).
   - `replace_text` only calls `make_mut` on slides whose text matches (lib.rs:6320-6326), so no record is copied.
   - `staged_package(false)` is the same full serialization that the render paths at lib.rs:4565-4827 use on template decks.
   - The live deck is then replaced with a clone that shares every `Arc`, so `to_bytes() == saved` holds.
4. **Empty import.** `import_slides(&held, &[], ..)` passes the insert-index and layout checks (lib.rs:10485-10505) and returns `Ok((Vec::new(), Vec::new()))` at lib.rs:10506-10508.
5. **Duplicate import.**
   - `[0, 0]` collapses to one `HashSet` entry, giving `invalid_presentation_mutation(OPERATION, "duplicate selected source slide".into())` at lib.rs:10509-10515.
   - That builds `Error::InvalidPresentationMutation { operation, message }` (lib.rs:23000-23002), so the `matches!` guard holds.
   - Nothing is staged before that point.
6. **Refusal.**
   - The payload starts with `F`, so it matches no signature in `ImageFormat::sniff` (oxml-media/src/lib.rs:180-202).
   - With both sizes `None`, `picture_dimensions` returns `UnsupportedPicture` (lib.rs:21623-21626).
   - That happens inside the candidate's `append_picture` (lib.rs:23434), so `*self.presentation = candidate` (lib.rs:23452) never runs, and `failed` is true.
   - The only live effect is the designed detach in `shapes_mut_at`, a content copy of slide 0 through `owner_data_mut` (lib.rs:6254 and 6821).
7. **New value assertions.**
   - The slide count, `id` and `part_name` are equal.
   - `to_xml` is equal because the detached record is a clone of the same `CT_Slide`.
   - `package.parts` is equal because the live package was never touched.
   - `original.to_bytes() == before_failure.to_bytes()` holds. The detached slide 0 is no longer `holds_slide`, so staging reparses the stored part and compares it with the model (lib.rs:5816-5829). They are equal, so the bytes are kept.
   - The `debug_assert` in `to_bytes` still holds because the content is unchanged.
8. **Remaining assertions.** `original.to_bytes() == saved` and `held.to_bytes() == saved` follow from points 3, 6 and 7.
9. **Marker.** `F299_CONTROL_PASS complete-fallback` is printed at lib.rs:32763-32765.

I found no other `unwrap`, index or `debug_assert` on this path that the old source fails. `f295_assert_complete_presentation_clone` keeps its other callers at lib.rs:32479-32501 and 43124-43126, so it does not become dead code.

**The value comparison is still meaningful for observable state.** It binds every slide model, every package part payload and the complete saved bytes, which include relationships, content types and any layout or master model change, of the refused deck against its pre-refusal clone and the original save. It correctly drops only the pointer identity that the plan says no-op helpers may break. Its limits for later work are recorded in N5.

**Transport unchanged and sound.** The only controller change is the map pin, and it equals the hash of SOURCE_MAP.json on disk. The pass 2 conclusions on signal handling, observed counts, artifact identity, membership, classification and the absence of any false-success path still apply. The other seven cohort tests and the production code are untouched by FIXTURE2, so their pass 1 analysis stands.
