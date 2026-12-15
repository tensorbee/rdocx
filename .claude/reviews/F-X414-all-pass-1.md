# Microscope Review: F-X414 (Pass 1)

**Feature**: `F-X414`, Expose chart axis log scaling, crossing position, rounded corners, fonts and legend placement
**Scope**: working tree on `work/f-x414-gemini`
**Lenses**: correctness, spec, schema, security, bindings, hygiene
**Findings**: 0 critical, 0 major, 0 minor

## Summary

Reviewed the `oxml-chart`, `rdocx`, `rpptx`, `rdocx-py`, `rpptx-py` and HLD diff against `.claude/plans/F-X414-design.md` (A1 to A5, C1 to C3, Q-S962-04, Q-S962-05).

## Lens results

- **Correctness**: 0 findings. Log-axis validation (`2.0..=1000.0`, finite, Scatter-only `x_log_base`), positive-value domain checks in `positive_plot_value_domain`, equidistant log-space projection in `normalized_value_scaled`, `Axis::crosses` claiming on parse (`crates/oxml-chart/src/lib.rs:8884`), and `word_and_powerpoint_chart_pixels_are_identical` updated archive SHA-256 constants (`crates/rdocx/src/document.rs:107958-107961`) for the approved default `<c:roundedCorners val="0"/>` all pass.
- **Spec & schema**: 0 findings. `c:roundedCorners` emits before `c:chart`, `c:crosses` emits at slot 14/15 of `CT_ValAx`/`CT_CatAx`, `c:legend` emits `c:legendPos`, `c:layout`, `c:overlay val="0"` and optional `c:txPr` in `CT_Legend` sequence order, and HLD `05`, `09`, `10` match the shipped API.
- **Security**: 0 findings. Font names are XML-escaped and checked with `reject_non_xml_characters`, numeric bases and font sizes are range-checked and checked for finiteness, and Python bindings reject booleans for float fields and non-booleans for `rounded_corners`.
- **Bindings**: 0 findings. `Crosses` and `ChartFont` are re-exported in `rdocx` and `rpptx`. Python `CategoryChartData` and `XyChartData` accept matching keyword arguments and `ChartFont`, while preserving `_data()` backwards compatibility. `wasm32-unknown-unknown` check and `clippy -D warnings` pass.
- **Hygiene**: 0 findings. `git status` shows only the 12 planned source/plan/HLD files plus this review file. Zero untracked scratch, fixture, PDF, PNG or binary artifacts exist in the worktree. Shared `CARGO_TARGET_DIR` was used with zero duplicate target directories created.

## Verification record

- `cargo test -p oxml-chart -- --skip fx215_qualified_corpus_replacement_cardinalities`: 112 passed, 0 failed.
- `cargo test -p rdocx --lib chart`: 31 passed, 0 failed (3 ignored external Word/Pages evidence tests).
- `cargo test -p rpptx --lib chart`: 8 passed, 0 failed.
- `cargo clippy -p oxml-chart -p rdocx -p rpptx --all-targets --all-features -- -D warnings`: pass.
- `cargo clippy -p rdocx-py -p rpptx-py --lib -- -D warnings`: pass.
- `cargo check --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm`: pass.
- `python3 scripts/prose_check.py`: 0 violations.
