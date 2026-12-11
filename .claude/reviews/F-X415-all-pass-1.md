# Microscope Review: F-X415 (Pass 1)

**Feature**: `F-X415`, Add typed per-series chart styling, markers and native trendlines
**Scope**: working tree on `work/f-x415-gemini`
**Lenses**: correctness, spec, schema, security, bindings, hygiene
**Findings**: 0 critical, 0 major, 0 minor

## Summary

Reviewed `oxml-chart`, `rdocx`, `rpptx`, `rdocx-cli`, `rpptx-cli`, `rdocx-py`, `rpptx-py` and HLD updates against `.claude/plans/F-X415-design.md` (A1 to A4, C1 to C3, Q-S962-06 Option B).

## Lens results

- **Correctness**: 0 findings. `ChartData::series` uses `Vec<ChartSeries>` with `ChartSeries::new(name, values)`, per-series `SeriesStyle` overrides palette color, line width (`pt * 12_700` EMUs) and preset dash (`a:prstDash`), `MarkerSymbol::None` emits `<c:marker><c:symbol val="none"/></c:marker>` distinct from absent `marker: None`, `Trendline` validates polynomial order `2..=6` and rejects Pie, Doughnut and Radar charts, and native line and scatter geometry honors line width, dash arrays and per-series marker visibility and color.
- **Spec & schema**: 0 findings. `Series::to_xml_for_plot` emits `spPr`, `marker`, `dPt`, `dLbls`, `trendline`, `cat`/`xVal`, `val`/`yVal`, `bubbleSize` in strict ECMA-376 `xsd:sequence` order. Clean typed `<c:marker>` and `<c:trendline>` elements are claimed on parse to prevent round-trip duplication, while foreign or extended markers and trendlines remain preserved verbatim in `raw_children`. HLD `05`, `09` and `10` are updated.
- **Security**: 0 findings. All numeric sizes (`size_pt` `2..=72`, `line_width_pt` `0.05..=1584.0`, polynomial order `2..=6`) are validated before writing XML, and Python bindings reject bool inputs for numeric fields and invalid enum values cleanly.
- **Bindings**: 0 findings. `rdocx` re-exports all new types directly and `rpptx` re-exports `oxml_chart::LineDash as ChartLineDash` to avoid shadowing `rpptx::LineDash`. Python `CategoryChartData` and `XyChartData` accept `style` and `trendline` on `add_series` and export `MarkerStyle` and `SeriesStyle`. `wasm32-unknown-unknown` and `clippy -D warnings` pass.
- **Hygiene**: 0 findings. `git status` shows only the 19 planned source, test, plan and HLD files plus this review file. Zero untracked, scratch, PDF, PNG or binary artifacts exist in the worktree. Shared `CARGO_TARGET_DIR` was used with zero duplicate target directories created.

## Verification record

- `cargo test -p oxml-chart -- --skip fx215_qualified_corpus_replacement_cardinalities`: 115 passed, 0 failed.
- `cargo clippy -p oxml-chart -p rdocx -p rpptx -p rdocx-cli -p rpptx-cli --all-targets --all-features -- -D warnings`: pass.
- `cargo clippy -p rdocx-py -p rpptx-py --lib -- -D warnings`: pass.
- `cargo check --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm`: pass.
- `cargo fmt --all --check`: pass.
- `python3 scripts/prose_check.py`: 0 violations.
