# F-X421 ready for integration

**F-ID**: F-X421
**Owner**: gemini
**Branch**: work/f-x421-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x421-gemini
**Base**: 812f0ce256c7fe01eca71a69bd5946e9d2582461
**Head**: ebf0e04576963b8917fedf8a0cc51d85217b6be6
**Design plan**: .claude/plans/F-X421-design.md
**Microscope**: .claude/reviews/F-X421-all-pass-2.md, 0 defects, 0 smells, 0 nitpicks
**Verify**: /verify --scoped F-X421, pass
**Hash harness**: unchanged, 49/49 hash entries match
**Test gate**: regression (`fx421_compare_handles_renumbered_toc_bookmarks`, `fx421_compare_handles_shifted_footnote_ids`, plus 55/55 bookmark and footnote comparison lib tests covering F-X390/F-X391/F-X392/F-X406/issue430, 59/59 `issue430_` integration tests, `clippy -p rdocx -p rdocx-cli --all-targets --all-features -- -D warnings`, `cargo fmt --all --check`, `cargo check --target wasm32-unknown-unknown -p rdocx-wasm`, `prose_check.py`, `sync_agent_skills.py --check`, `hash_harness.py --check`), pass

## Summary

Implemented A1 (`#453` renumbered generated heading bookmarks), A2 (`#430` shifted footnote IDs) and A3 (preserved strict custody refusals) in `crates/rdocx/src/comparison.rs` and added comprehensive regressions in `crates/rdocx/tests/regression_test.rs`. In `Document::compare_with_options`, bounded identity reconciliation runs on the private prepared edited copy without mutating caller inputs: renumbered `_Toc*` and `_Ref*` heading bookmarks match by prefix family and paragraph style plus visible text and remap back to original IDs/names while colliding new entries allocate fresh non-colliding IDs/names across all story parts and update matching `w:hyperlink/@w:anchor`, `w:fldSimple/@w:instr` and `w:instrText` references simultaneously. Shifted normal footnote IDs match in anchor order by non-empty body text (with an order-preserving anchor-paragraph text fallback inside gaps) and remap shifted IDs back to original IDs while allocating fresh non-colliding IDs for newly inserted notes across `word/footnotes.xml` and all admitted reference story parts. Fixed non-remapped bookmark/footnote owners, single-document duplicate or dangling graphs, colliding custom bookmarks and moved common footnote references (F-X392) retain their existing strict refusals. Updated `docs/hld/03-architecture.md` and `docs/hld/12-testing-strategy.md`, remediated Pass 1 findings (D1, D2, S1 and S2), and passed `/microscope F-X421 --working` Pass 2 with `0 defects, 0 smells, 0 nitpicks`.
