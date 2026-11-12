# F-X299, old-baseline-source-transport, pass 2

**Reviewed**: Affected delta after pass 1.
- **Source.** /private/tmp/s961-f299-claude-baseline-1/FIXTURE.patch, which changes 3 lines in crates/rpptx/src/lib.rs. A fresh `diff` of before-fixture-lib.rs against the worker file shows exactly those 3 lines. before-fixture-lib.rs hashes to cb91dbc7, the pre-fixture map row.
- **Source maps.** SOURCE_MAP.pre-fixture.json is 9a146bfe and the new SOURCE_MAP.json is 47082682fec58a9ac8a983a5ffb7748b2d855006594541789e47df90182c1ff8. Both hold 4647 rows with the same keys, and only crates/rpptx/src/lib.rs differs. Every current worker file matches the new map.
- **Controller.** /private/tmp/s961-f299-claude-baseline-1/run-old-baseline.py, SHA256 5b65b9c4b41b795b7a1a5c8f9a2cc33b5e896b4858674024238699e7d1ebbba2 as read, 125 lines, unexecuted. run-old-baseline.pass1.py still hashes to b51fc2d3, the pass 1 input. PASS1_TO_PASS2.diff equals a fresh diff of the two files.
- **Format check.** format-check-2.out is 0 bytes.

**Reviewer**: claude independent source and transport reviewer subagent
**Verdict**: 1 defect, 0 smells, 3 nitpicks

I ran no cargo, rustc, rustfmt, controller or product code.

## Defects

### D1 (retained), the rpptx positive control still cannot pass on old code, now at the clone-equality assertion
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/rpptx/src/lib.rs:32745`

**The refusal now fires as intended.**
- The bytes `F299 distinct unprobeable non-image payload` start with `F`. That matches none of the signatures in `ImageFormat::sniff` at crates/oxml-media/src/lib.rs:180-202. `is_svg` needs a leading `<svg` after any prolog (lib.rs:737-769 there), and the EMF and WMF checks need binary headers.
- With width and height both `None`, `picture_dimensions` skips the early return at rpptx lib.rs:21620. It reaches `ImageFormat::sniff(..).is_none()` at lib.rs:21623 and returns `UnsupportedPicture` at lib.rs:21624-21626.
- That happens inside `append_picture` on the candidate (lib.rs:23434), before the candidate's package or media clone. `*self.presentation = candidate` (lib.rs:23452) never runs, so `failed` is true and the assertion at lib.rs:32741-32744 holds.

**The new problem is that the live owner is detached before the refusal.**
- `original.shapes_mut(0, &[])` (lib.rs:32729-32731) calls `shapes_mut_at`. That function runs `self.owner_data_mut(owner)?` on the live presentation at lib.rs:6254, before it returns `ShapesMut`.
- For a slide owner, `owner_data_mut` runs `Arc::make_mut(&mut self.slides[index])` (lib.rs:6821).
- `before_failure` (lib.rs:32728) and `held` (lib.rs:32708) are clones that share that slide `Arc`, so `make_mut` copies the `SlideRecord` and gives `original.slides[0]` a new allocation.
- After the refusal, `f295_assert_complete_presentation_clone(&original, &before_failure)` at lib.rs:32745 reaches `assert!(Arc::ptr_eq(a, b))` in the slides loop at lib.rs:43042, and that assertion fails.
- The test panics before the byte assertions at lib.rs:32746-32747 and before `F299_CONTROL_PASS complete-fallback` at lib.rs:32748-32750.
- As in pass 1, the controller would classify case 5 as `unexpected` and stop at run-old-baseline.py:117, and the oxml-opc cases 6 and 7 would not run.

The pass 1 input had the same latent detach, which its earlier failing assertion masked.

**The behaviour is acknowledged, not a product defect.** The detach is real old behaviour that the plan records as intentional cost ("No-op helpers may still detach before discovering no change. That real cost remains", .claude/plans/F-X299-design.md, gateway section). A pointer-identity expectation across `shapes_mut` therefore contradicts both the old source and the plan.

**Fix.** Keep the content and atomicity checks without asserting slide `Arc` identity across `shapes_mut`. The existing byte assertions at lib.rs:32746-32747 already cover that ground. A content comparison that does not use `ptr_eq` for the touched slide, or `saves_as`, would also do. The failure must also not be relabelled as a work RED.

## Smells

None found.

S1 is resolved, as described under Not found.

## Nitpicks

- N1 (retained). `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/rpptx/src/lib.rs:1333`, `FX299_FORCE_OLD_IMPORT_MAX` is still referenced only by the test gated on `debug_assertions` and `default-template`. A release or no-default-features test build would warn that it is never used.
- N2 (retained). `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/oxml-opc/src/package.rs:1892`, `is_as_read` comparisons and counter scans are still uncounted. The plan asks for this in the matching GREEN observation.
- N3 (retained, partly addressed). `/private/tmp/s961-f299-claude-baseline-1/format-check-2.out` now retains the raw output, which is empty. No PID, argv or wait-exit record sits beside it, so "exited 0" is still a claim. Empty output is consistent with a passing `--check`.

## Not found

- **N4 resolved.** run-old-baseline.py:121-123 now writes the observed RED and PASS counts. The success gate at lines 119-120 is unchanged.
- **S1 resolved.**
  - `_term` (lines 59-60) turns SIGTERM into KeyboardInterrupt. It is installed after the output directory and excepthook exist and before the target is created or any child is spawned.
  - The grace path (lines 37-40) now catches any exception during the 30 second wait and sends SIGKILL to the child's session if the child is still alive. It then reaps the child, and `finally` (line 43) records the wait exit.
  - The bare `raise` at line 41 re-raises the original interrupt, so the hook records COMPLETE.json with `outer_exit: 1`.
  - These lines match the reviewed sibling at /private/tmp/s961-f297-current-green-1/run-green.py:24-25 and 34-40.
- **Map pin.** Line 52 pins 47082682, which matches the new SOURCE_MAP.json on disk. The per-child source guard therefore binds the post-fixture tree.
- **No new route to success.** The delta changes only signal handling, the map constant and the COMPLETE fields. Artifact identity, `fresh: false`, the executable-in-target rule, the retained-copy hash, membership, the per-case classification and the stop on `unexpected` are byte-identical to pass 1. No new write outside baseline-1/ or the target.
- **Fixture scope.** The fixture delta touches only the positive control's input bytes and sizes. Production code and the other seven tests are unchanged, so the pass 1 findings for those seven cases still apply.
