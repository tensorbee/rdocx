# F-X286, related-slice, pass 2

**Reviewed**: affected pass over the same worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x286-claude`, Base 68517c2c, still exactly 7 dirty paths. The live `git diff` is byte-identical to `/private/tmp/s961-f286-slice-1/SLICE.patch`, SHA256 b4671ad4c6ddfa23c9acf92c10c79e50951b1b90a1e4f245a958dca99598d8b1. paragraph.rs is blob e4cf9164, SHA256 105f32d1. The pass-1 baseline `nitpick-1/SLICE-pass1.patch` hashes to the pass-1 9280118e. The delta is `nitpick-1/PASS1_TO_PASS2.diff`, recorded runs 14 to 19. Installed evidence is `/private/tmp/s961-f286-installed-preparation-1/attempt-1` (COMPLETE.json, OUTCOMES.json, red/green JUnit, stdout, receipts, RED_TREE.json, SOURCE.json, RED_SOURCE.json, wheels, venvs).
**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

None.

## Smells

None. S1 from pass 1 is closed.

S1 asked for an installed RED of the shipped regression on paragraph.rs 6c3d87fe and an installed GREEN on the guarded source. Both now exist, and I verified each from the raw artifacts, not from the summary.

- **Source binding.** `RED_TREE.json` and my own comparison of `SOURCE.json` with `RED_SOURCE.json` show 4722 entries each, differing only in `crates/rdocx-py/src/paragraph.rs`: green 105f32d1, red 6c3d87fe. The red-tree file on disk hashes to 6c3d87fe (the HEAD blob 4b6b5e83). The red-tree test_core.py (d10bb61f) and rdocx-py document.rs (bec058de) equal the live worker files. I rehashed all 4722 tracked live files and found zero mismatches against `SOURCE.json`.
- **Artifact identity.** The red wheel was compiled from `attempt-1/red-tree/crates/rdocx-py` (red-wheel-build.stderr). The green wheel was compiled from the live worker crate (green-wheel-build.stderr). The wheel files hash to ead545a1 and f5f98fa6, and the installed `_rdocx.abi3.so` files to ad0cf114 and 84a83918, all matching COMPLETE.json. Both pytest receipts record `rdocx._rdocx` loaded from the matching venv site-packages, not from a source tree.
- **RED.** The red JUnit file reports 3 tests and 1 failure. `test_fx286_related_paragraph_text_uses_checked_cell_publication` passed setup and failed in call with `AssertionError` at `tests/test_core.py:23419`, the literal member assertion `_fx286_related_members(saved) == expected`. pytest reported 9 identical members and only `word/document.xml` differing. That assertion comes after the held-paragraph refresh, the immutable item snapshot, the `rdocx.StaleElementError` run check and the adjacent-cell assertions, all of which passed on old source. The failure is therefore the namespace publication delta and nothing in setup. The two companion cases passed on red as non-discriminating controls. The receipt shows pytest exit 1, stage `pytest-main-returned`, no collection errors and nothing deselected.
- **GREEN.** The green JUnit file reports 10 tests, 0 failures, 0 errors and 0 skipped, run from the live worker's test_core.py. The cases are the three fx286 tests, issue437 cell edits False and True, issue437 control-owned table 0, 1 and 2, and fx283 cell text False and True. The installed `StaleElementError` (`test_core.py:23408`) and `RdocxError` (`:23456`) class assertions now hold on an installed wheel. That closes the pass-1 gap where they were observed only as `RuntimeError`.
- **Mechanism.** This is the installed path `verify.md:113` requires. The PyO3 diagnostic runs 5 and 7 stay supporting evidence only. No permanent in-tree binding lib test is needed, because `test_core.py:23390` is the in-tree control and it fails against the reverted guard.

## Nitpicks

None. All four pass-1 nitpicks are fixed, and the delta contains nothing else.

- **N1.** `crates/rdocx-py/src/paragraph.rs:963-967`. The comment now says earlier handles follow their owner scope and that a held Related paragraph stays usable while its earlier runs are stale. This matches `test_core.py:23405-23409` and the GREEN run.
- **N2.** `docs/hld/12-testing-strategy.md:4851-4856`. The HLD now says the in-tree gate compares against pinned literal bytes, that the Native checked operation is pinned to those bytes, and that direct public versus Native comparison is an external runner check. That is accurate. The env hook at `crates/rdocx/src/document.rs:56922` and `crates/rdocx-py/tests/test_core.py:23420` remains but is now documented truthfully, which resolves the nitpick as written.
- **N3.** The doubled blank lines after the HLD 03, 04, 10 and 12 insertions are gone.
- **N4.** The extra blank line before the appended block in test_core.py and the leading blank line inside `mod tests {` are gone.

I checked the content of `PASS1_TO_PASS2.diff` directly. Apart from index and hunk-header lines, it holds only the paragraph.rs comment rewrite, the HLD 12 sentence rewrite and six removed blank lines. The guard lines, every test body and every other HLD sentence are unchanged. Runs 14 to 19 on these exact blobs passed:
- fmt, check and strict clippy
- the three Native fx286 tests (3 passed)
- prose_check (0 violations)

## Not found

- **Correctness and contract.** The guard at `paragraph.rs:976-978` is unchanged from pass 1 and still matches `F-X286-design.md:593-600`.
- **Scope.** No new claim touches the Body and Cell LocalCell routes, the 28 BindingPieces differences or any final obligation. COMPLETE.json states that scope exclusion explicitly.
- **Other aspects.** Pass 2 found nothing new in panics, structure or OOXML.
- **F-X298 overlap.** The pass-1 assessment is unaffected, since the delta only removes blank lines and edits prose and a comment.

## Not completed

- No execution was performed in this pass. Every outcome above comes from the recorded runs and the installed attempt-1 artifacts.
- RED ran only the three fx286 cases, not the seven Cell and Run controls. Those are positive controls, needed only on GREEN.
