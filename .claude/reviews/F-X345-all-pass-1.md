# F-X345, all, pass 1

**Reviewed**: working tree diff against `4d918ea9937b75135fa8c8131f426bfe1567ba77`, 4 files, +1796/-137 lines (`crates/rdocx-html/src/markdown.rs`, `crates/rdocx/tests/regression_test.rs`, `docs/hld/10-bindings-spec.md`, `docs/hld/14-development-backlog.md`).
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: Checked all five Markdown Ruby consumer seats (`emit_paragraph` fenced preformatted and quoted preformatted blocks at `crates/rdocx-html/src/markdown.rs:258-278`, `raw_runs_reading`/`raw_field_reading`/`raw_content_reading` at `crates/rdocx-html/src/markdown.rs:1043-1158`, `reference_text`/`reference_ahead`/`run_has_ampersand` at `crates/rdocx-html/src/markdown.rs:1166-1213`, `collect_ruby_segments`/`collect_run_segments`/`collect_field_segments` at `crates/rdocx-html/src/markdown.rs:1221-1451`, and `collect_run_pieces` outer-code and ordinary branches at `crates/rdocx-html/src/markdown.rs:1531-1755`). Verified reading notation `BASE (READING)`, empty annotation delimiter suppression, empty base without leading space, both-empty omission, preserved annotation whitespace, inherited marks with explicit child false overrides, Q-S961-INT-2316 four-piece gap/flank outputs (`**BASE** **(READING)**` and `**BASE** <strong>(</strong>READING<strong>)</strong>`), Q-S961-INT-2310 fenced no-Ruby Simple field visibility preservation across New, unchanged Parsed, changed Parsed, mixed Ruby and nested Simple cases, outer and inner code boundaries, F-X349 `prepare_field_display` single preparation per request with ordered `CT_P` local lifetime and exact original scalar/refusal fallback, and bounded cross-boundary entity lookahead.
- `contract`: Checked against `.claude/plans/F-X345-design.md`, `docs/hld/10-bindings-spec.md:5882-5902` and `docs/hld/14-development-backlog.md:9721-9732`. Production edits stay strictly in `crates/rdocx-html/src/markdown.rs`, tests stay in existing carriers (`crates/rdocx-html/src/markdown.rs` and `crates/rdocx/tests/regression_test.rs`), HLD updates cover only the two listed `## HLD impact` files, sprint trackers (`BACKLOG.md`, `CURRENT_SPRINT.md`, `AS_BUILT.md`, `SPRINT_TRACKER.md`) are untouched, and no public API, dependency, feature flag or baseline changed. Note that external `cmark-gfm` second-reader and installed Python/WASM/CLI union checks remain pending for the final integrated sprint gate per the approved plan schedule.
- `panics`: Audited every slice and index in the production diff (`para.runs[run_idx + 1..]`, `rt_runs[rt_index + 1..]`, `base_runs[base_index + 1..]`, `run.content[index + 1..]`, `runs[index + 1..]`). Every index originates from `.iter().enumerate()`, so `idx + 1 <= len` always holds. Zero `unwrap`, `expect` or unchecked arithmetic added to production code.
- `ooxml`: Read-only traversal uses borrowed `CT_Ruby::base_runs()` and `CT_Ruby::ruby_text()` without COW detachment or live document mutation. Unmodeled raw ruby subtrees remain under F-X358 preservation without reparsing.
- `tests`: Confirmed genuine provider-Base semantic RED on all 4 new test selectors (2 unit in `rdocx-html` and 2 Native in `rdocx/tests/regression_test.rs`) where provider base text passed and only annotation was absent, followed by GREEN on the fixed code. Verified full `rdocx-html` (31 unit, 9 injection, 1 doctest), `rdocx` ruby regressions (8/8) and integrations (7/7), `rdocx` markdown regressions (12/12 including F-X335, F-X337, F-X349, F-X370 and 981 `pulldown-cmark` neighbor/literal cases), `rdocx-cli` markdown and convert tests (4 + 1 + 2), strict `clippy --all-targets --all-features -- -D warnings`, `cargo fmt --all --check`, `wasm32-unknown-unknown` check for `rdocx-wasm`, `hash_harness.py --check` (49/49 match), and 12 compilable mutants (M1 through M11 plus Q2310 ordered/nonordered M12a/M12b) killed with exact SHA-256 source restoration.
- `structure`: Checked `AGENTS.md` structural rules. Zero new traits, zero new wrapper structs, zero new crates or files under `tests/`. The private `raw_runs_reading` helper's `impl IntoIterator<Item = &'a CT_R>` parameter is instantiated two concrete ways today (`Vec<&CT_R>` from `accepted.runs()` and `&[CT_R]`/`slice::Iter` from `ruby.base_runs()`, `ruby.ruby_text()` and `cached_result_runs()`). Exhaustive matches replace the prior code-branch wildcard in `collect_run_pieces`.
- `hygiene`: Checked `git status` and `.claude/scratch/`. Zero untracked files, zero temporary scripts or leftover scratch directories, and zero temp files written by any new test (all Native fixtures operate in memory via `Cursor<Vec<u8>>`).
