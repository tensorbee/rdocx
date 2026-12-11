# F-X413e ready for integration

**F-ID**: F-X413e
**Owner**: gemini
**Branch**: work/f-x413e-gemini
**Worktree**: /Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x413e-gemini
**Base**: 5184919451ad6b0ade66d2662d4ad84c21cdae70
**Head**: 3e05d5fed3ec6bb5c8c71c4e3d6ddfb30d5a9a61
**Design plan**: .claude/plans/F-X413e-design.md
**Microscope**: .claude/reviews/F-X413e-all-pass-2.md, 0 defects, 0 smells
**Verify**: /verify --scoped F-X413e, pass
**Hash harness**: unchanged, 49/49 hash entries match
**Test gate**: differential (`bombs_2612` redline 100.00% on 96/96 public and 110/110 all cells, `redline_1000` 998/1000 generate and 98.0% neutral / 98.5% rdocx both-ok, plus 2 `fx413e_*` regression suites and CLI admission/best-effort integration test), pass

## Summary

Extended `DocumentAdmissionLimits::CLI_DEFAULT` in `crates/rdocx/src/document.rs` with `reject_doctype`, `max_xml_depth` (`128`), `max_sections` (`1,000`) and `max_attributes_per_element` (`2,000`) plus explicit VBA macro-class refusal text so `rdocx compare`, `rdocx revision accept` and `rdocx revision reject` reach `100.00%` on `bombs_2612` redline (`0.731s` max wall time, `0` leaks, `0` entity expansions). Added `Document::compare_best_effort` in `crates/rdocx/src/comparison.rs` and `rdocx compare --best-effort` in `crates/rdocx-cli` (keeping strict XML-custody comparison as the default), achieving `998/1000` generate, `98.0%` neutral both-ok (`97.9%` strict, `0` errors) and `98.5%` `rdocx` accept/reject parity on `redline_1000`. Updated `docs/hld/12-testing-strategy.md`, added synthetic in-code regressions, and remediated Pass 1 microscope findings D1, D2 and S1 to `0 defects, 0 smells, 0 nitpicks` in Pass 2.
