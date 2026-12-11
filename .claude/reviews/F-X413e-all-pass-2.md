# Microscope review, F-X413e, pass 2

**Target**: working tree on `work/f-x413e-gemini` against base `5184919451ad6b0ade66d2662d4ad84c21cdae70`
**Scope**: `all` (`correctness`, `contract`, `panics`, `ooxml`, `tests`, `structure`, `hygiene`)
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Pass 1 remediation check

- **D1 resolved**: `compare_best_effort_fallback` now clones `base_snapshot.package` and uses `base_snapshot.doc_part_name` across both initial assembly and clean-package retry (`crates/rdocx/src/comparison.rs:40732-40780`), and preserves `w:headerReference` / `w:footerReference` (`r:id`) on reused base packages while stripping them on fresh-package fallback (`crates/rdocx/src/comparison.rs:38875-38879`, `:39832-39850`, `:40781-40798`). Verified by `fx413e_compare_best_effort_handles_mismatched_stories_tables_strict_ooxml_and_revisions` asserting `"Original Base Header"` survives fallback.
- **D2 resolved**: `sanitize_w_subtree` now tracks `<w:numPr>` with `num_pr_mark` and truncates the buffered `<w:numPr>` output if no valid `<w:numId>` is present, and the dead `sub_start` placeholder was removed (`crates/rdocx/src/comparison.rs:38931-39062`).
- **S1 resolved**: `cli_compare_enforces_admission_limits_on_both_operands` now exercises `rdocx compare --granularity word --best-effort` plus `rdocx revision accept` and `rdocx revision reject` end to end via the CLI binary on a mismatched-header/footer pair (`crates/rdocx-cli/tests/integration.rs:11709-11805`).

## Findings

- **Correctness**: 0 findings.
- **Contract**: 0 findings.
- **Panics**: 0 findings.
- **OOXML**: 0 findings.
- **Tests**: 0 findings (`2/2` `fx413e_*` regression tests, `1/1` CLI integration test, `clippy -D warnings`, `wasm32`, `49/49` hash harness, `100.00%` `bombs_2612` redline, `998/1000` generate and `98.0%` neutral / `98.5%` `rdocx` both-ok on `redline_1000`).
- **Structure**: 0 findings.
- **Hygiene**: 0 findings (only expected tracked files modified, zero untracked scratch or `/tmp/rdocx_*` files).
