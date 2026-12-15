# F-X384, all, pass 2

**Reviewed**: working tree diff in `work/f-x384-gemini` (`crates/rdocx/src/comparison.rs`, `crates/rdocx/tests/regression_test.rs`, five HLD files, and `.claude/reviews/F-X384-all-pass-1.md`)
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Prior pass resolution

- **D1 closed** (`crates/rdocx/src/comparison.rs:20544-20705`): `inspect_resplit_run_source` now uses `NsReader` and requires `ResolveResult::Bound(Namespace(W_NS.as_bytes()))` on root `<w:r>` and depth-1 `<w:rPr>`/`<w:t>` elements (returning `Ok(None)` for any foreign depth-1 element), and uses `.get(...)` instead of direct byte indexing.
- **S1 closed** (`crates/rdocx/src/comparison.rs:13400-13560`, `20544`, `20735`): extracted shared private `try_merge_plain_run` helper used by both `coalesce_guard_control_runs` and `coalesce_guard_paragraph`, and replaced complex tuple return types with `ResplitRunSourceFacts` and `ResplitControlSide`. Also tightened `GuardItem::eq` and `GuardField::eq` via `resplit_effective_eq` so unsplit `F-X387` mixed-opaque and `Q194-SB` cases remain green while split matches enforce full `ResplitValue` equality and differing `docDefaults` under the same `styleId` are rejected.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: re-verified `inspect_resplit_run_source` namespace checks and safe slicing, `GuardItem::eq` and `GuardField::eq` split vs unsplit rules, `SourceSnapshots` frame-local formatting and Q2593 `copy_format_owner_from`, inline control, Complex/Simple Field, and three-phase `EquivalentResplit` VML/DrawingML textbox routes. No remaining defects.
- `contract`: `.claude/plans/F-X384-design.md` and all five HLD files (`03-architecture.md`, `04-opc-and-packaging.md`, `10-bindings-spec.md`, `12-testing-strategy.md`, `14-development-backlog.md`) match the implementation.
- `ooxml`: no OXML parser or serializer files were modified.
- `tests`: `fx384_equivalent_split_text_across_all_five_owners`, `fx384_equivalent_split_negative_controls_and_real_edits` and all four `fx387_protected_formatting_*` suites pass (`6/6`), along with `cargo clippy -D warnings`, `wasm32`, `49/49` hash harness entries and `7/7` golden PNG buffers.
- `structure`: zero new traits, generics, crates, modules, files or feature flags were introduced.
- `hygiene`: `git status --untracked-files=all` contains only expected tracked changes and `.claude/reviews/F-X384-all-pass-{1,2}.md`, with zero ad hoc or leftover temporary files in the worktree.
