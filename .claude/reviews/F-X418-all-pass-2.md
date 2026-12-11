# F-X418, all, pass 2

**Reviewed**: working tree diff against `0212353ad03d1f928d7f302e2a0c917103d99c94` (15 files changed, 2333 insertions, 67 deletions)
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Pass 1 remediation verified

- **D1 (`crates/rdocx-cli/src/commands.rs:2415` and `crates/rdocx-cli/src/commands.rs:2620`)**: verified `ensure_output_paths_allowed(&output_paths, file, force)?` executes before `std::fs::create_dir_all` in both `render` (`--grid`) and `thumbnail`. Refused runs now leave no stray directories on disk.
- **D2 (`crates/rdocx-layout/src/paginator.rs:3025`)**: verified `Pager::lookahead_wraps` checks `let is_framed_para = block.paragraph().is_some_and(|para| para.frame.is_some())` and skips flow-height accumulation for out-of-flow framed paragraphs.
- **S1 (`crates/rdocx-layout/src/engine.rs:10220`)**: verified `paragraph_cache_entry_bytes` accounts for `block.frame` (`size_of::<CT_FramePr>()`, all seven `Option<String>` fields and `extra_attributes`).

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: re-checked `oxml-chart` 3rd undeclared `c:axId` resolution, combo `<c:barChart>` plus `<c:lineChart>` shared and dual value-axis scaling, `rdocx-layout` cached TOC `PAGEREF` preservation and `w:basedOn` TOC style detection, `w:framePr` grouping and out-of-flow placement, and `rdocx` contact-sheet thumbnail compositing. No remaining defects.
- `contract`: verified all four acceptance criteria (A1 through A4), test matrix cases (C1 through C3), HLD updates (`08-rendering-spec.md`, `09-charts-spec.md`, `10-bindings-spec.md`) and `F-X417` undeclared-axis validation compatibility.
- `panics`: checked every new production path across `oxml-chart`, `rdocx-layout`, `rdocx`, `rdocx-cli` and `rdocx-py`. Zero panicking `unwrap`, `expect`, unchecked indexing or overflow paths on untrusted inputs.
- `ooxml`: verified raw `c:axId` preservation on round-trip, byte-identical combo `c:plotArea` preservation, `w:framePr` merge and `w:basedOn` cycle cap.
- `tests`: verified `fx418_*` tests across `oxml-chart`, `rpptx`, `rdocx` and `rdocx-cli`, full `rdocx-layout` unit suite (`460 passed`), `oxml-chart` non-corpus unit suite (`117 passed`), `clippy -D warnings` (workspace crates plus `rdocx-py`), `wasm32` target check and `hash_harness.py --check` (`49 entries match`).
- `structure`: verified no new traits, generics, wrapper types, feature flags or extra files were introduced.
- `hygiene`: verified clean `git status`, zero untracked scratch or temp files, zero prose violations and zero skill drift.
