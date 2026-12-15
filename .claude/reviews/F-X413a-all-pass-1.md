# Microscope review: F-X413a (all lenses, pass 1)

**Feature**: F-X413a (Reproduce neurotic_docx_bench 2026-12 baseline and fix all 11 conversion failures)
**Branch**: `work/f-x413a-gemini`
**Reviewer**: gemini
**Scope**: Working diff across `oxml-core`, `oxml-opc`, `oxml-drawing`, `oxml-chart`, `rdocx-oxml`, `rdocx`, `docs/hld/04-opc-and-packaging.md` and `docs/hld/12-testing-strategy.md`

## Summary

0 defects, 0 smells, 0 nitpicks.

## Findings by lens

### Correctness

0 findings. All four root causes from the 11 failing `convert_1000` fixtures are fixed cleanly and verified against the real fixtures (`11/11` converted) and five synthetic local tests (`oxml-opc` unit test, `rdocx-oxml` self-closing refresh unit test, and four `rdocx` integration regressions covering A1 to A4). Negative controls remain enforced: generic `application/xml` `<Default>` is refused, foreign `urn:other` `settings.xml` returns `MissingElement("settings root")`, and dual Transitional plus Strict `officeDocument` relationships are refused.

### OOXML and schema discipline

0 findings. Strict ISO/IEC 29500-1 namespaces, relationship types and `ST_UniversalMeasure` length units (`pt`, `in`, `cm`, `mm`, `pc`, `pi`) are accepted on read across `oxml-core`, `oxml-opc`, `oxml-drawing`, `oxml-chart`, `rdocx-oxml` and `rdocx`, while serializers continue emitting canonical Transitional namespaces and schema child order on write. Imported `Relationship::rel_type` values and unmodelled XML subtrees remain preserved verbatim.

### Structure and boundaries

0 findings. No new crate, module, trait, feature flag or public generic parameter was introduced. `oxml-*` crates remain independent of `rdocx-*` and `rpptx-*`.

### Security and robustness

0 findings. Self-closing `<w:ins .../>` and `<w:del .../>` expand safely without corrupting surrounding XML or source-map coordinates. Universal-measure parsing rejects scientific notation, non-finite inputs, unknown units and out-of-range values with existing error messages intact.

### Tests and evidence

0 findings. Scoped test runs passed: `oxml-core` (45/45), `oxml-opc` (109/109 including `strict_relationship_type_matching_covers_ooxml_strict_uris`), `rdocx-oxml` affected suites (181/181 including `self_closing_revision_expands_cleanly_on_refresh`), `rdocx` regression tests (4/4), plus all 11 previously failing `convert_1000` fixtures (`11/11` non-empty PDFs). `cargo clippy --all-targets --all-features -- -D warnings`, `cargo fmt --all --check`, `scripts/prose_check.py` and `scripts/sync_agent_skills.py --check` all passed with zero issues.

### Hygiene (disk and ad-hoc files)

0 findings. Worktree `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x413a-gemini` uses shared `CARGO_TARGET_DIR` with no local `target/` directory (`196M` total), zero untracked scratch files, zero leftover rendered PDFs or PNGs, and zero generated outputs outside `tempfile.TemporaryDirectory()`. `/tmp/neurotic_docx_bench` (`2.3G`) holds only the pinned benchmark fixtures required for remaining `F-X413b` to `F-X413e` work and is scheduled for deletion at `F-X413` umbrella completion.
