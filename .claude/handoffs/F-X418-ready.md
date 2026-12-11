# F-X418 ready for integration

**F-ID**: F-X418
**Owner**: gemini
**Branch**: work/f-x418-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x418-gemini
**Base**: 0212353ad03d1f928d7f302e2a0c917103d99c94
**Head**: 765117a8c8ebc21c392d8598e04c98afa8efdf0d
**Design plan**: .claude/plans/F-X418-design.md
**Microscope**: .claude/reviews/F-X418-all-pass-2.md, 0 defects, 0 smells, 0 nitpicks
**Verify**: /verify --scoped F-X418, pass
**Hash harness**: unchanged, 49/49 hash entries match
**Test gate**: regression (`fx418_pptxgenjs_third_axid_renders_without_placeholder`, `fx418_combo_bar_line_chart_renders_both_series`, `fx418_cached_toc_and_frame_pr_layout_fidelity`, `fx418_word_thumbnail_grid_generates_contact_sheet`, plus `rdocx-layout` 460/460 lib tests, `oxml-chart` 117/117 non-corpus lib tests, `fx417_pptx_validation_catches_bad_target_mode_and_undeclared_axis`, `run_page_break_pagination_reaches_fragments_fields_pdf_and_png`, `clippy -D warnings` on workspace crates and `rdocx-py`, `fmt --check`, `wasm32` check, `prose_check.py`, `sync_agent_skills.py --check`, `hash_harness.py --check`), pass

## Summary

Implemented all four F-X418 acceptance criteria (A1 through A4) across `oxml-chart`, `rdocx-layout`, `rdocx`, `rdocx-cli` and `rdocx-py`. Bar and line charts carrying three `c:axId` references with two declared axes (the `pptxgenjs` pattern) now render using the two declared axes while preserving the extra raw `c:axId` on round-trip and leaving strict missing-axis validation (`F-X417`) intact. Combo `<c:barChart>` plus `<c:lineChart>` plot areas now render bars beneath lines across both shared primary axes and dual value axes while keeping combo XML byte-preserved on save. Word layout now preserves cached TOC `PAGEREF` page numbers and non-underlined TOC entry styling (including `w:basedOn` TOC styles) and honors body `w:framePr` anchor alignment, dimensions and text wrap. Added deterministic Word contact-sheet thumbnail grid rendering via `Document::render_thumbnail_grid`, `rdocx thumbnail`, `rdocx render --grid` and `rdocx-py`. Updated `docs/hld/08-rendering-spec.md`, `docs/hld/09-charts-spec.md` and `docs/hld/10-bindings-spec.md`, remediated Pass 1 findings (D1, D2 and S1), and passed `/microscope F-X418 --working` Pass 2 with `0 defects, 0 smells, 0 nitpicks`.
