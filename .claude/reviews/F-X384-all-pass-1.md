# F-X384, all, pass 1

**Reviewed**: working tree diff in `work/f-x384-gemini` (`crates/rdocx/src/comparison.rs`, `crates/rdocx/tests/regression_test.rs`, and five HLD documents)
**Verdict**: 1 defect, 1 smell, 0 nitpicks

## Defects

### D1, Namespace-unaware element matching and unchecked byte slicing in inspect_resplit_run_source
`crates/rdocx/src/comparison.rs:20544-20680`

`inspect_resplit_run_source` uses `quick_xml::Reader` and checks `local == "rPr"` and `local == "t"` without verifying the resolved namespace URI is `W_NS`, allowing a foreign lookalike element (for example `<x:rPr/>` or `<x:t>`) inside a run to be misclassified instead of disqualifying split equivalence. In addition, lines `20618` and `20643` slice `scoped[before..after]` and `scoped[rpr_start_pos..after]` directly without `.get(...)` bounds/UTF-8 guards. Switch to `NsReader`, require `ResolveResult::Bound(Namespace(W_NS.as_bytes()))` on depth-1 `rPr` and `t` elements (returning `Ok(None)` for any foreign depth-1 element), and guard raw slices with `.get(...)`.

## Smells

### S1, Duplicated plain-run merge logic and complex tuple return types
`crates/rdocx/src/comparison.rs:13438-13476`, `crates/rdocx/src/comparison.rs:13543-13574`, `crates/rdocx/src/comparison.rs:13684`, `crates/rdocx/src/comparison.rs:20546`, `crates/rdocx/src/comparison.rs:20738`

`coalesce_guard_control_runs` and `coalesce_guard_paragraph` duplicate the exact same adjacent-plain-run merge block, and three private signatures trigger `clippy::type_complexity`. Extract a single private `try_merge_plain_run` helper and replace the verbose tuples with small concrete private structs (`ResplitRunSourceFacts`, `ResplitControlSide`).

## Nitpicks

None.

## Not found

- `correctness`: verified `Metadata.resplit_styles`, `SourceSnapshots` frame-local `format_paragraphs`/`format_owners` and Q2593 `copy_format_owner_from`, `resplit_effective_properties` matching `document.rs` cascade order, inline control equivalence, Complex and Simple Field result equivalence, three-phase `EquivalentResplit` VML/DrawingML textbox projection, and independent `GuardField`/`GuardItem` destination guards. No other correctness defects found.
- `contract`: verified `.claude/plans/F-X384-design.md` and all five HLD files (`03-architecture.md`, `04-opc-and-packaging.md`, `10-bindings-spec.md`, `12-testing-strategy.md`, `14-development-backlog.md`). No public signatures, options, defaults or outside-domain refusals changed.
- `ooxml`: no OXML parser or serializer files were modified.
- `tests`: verified `fx384_equivalent_split_text_across_all_five_owners` (all 5 owners across Run/Word/Character) and `fx384_equivalent_split_negative_controls_and_real_edits` (real edits, `None` vs `<w:rPr/>`, opaque `<w:t>`, differing `docDefaults` under same `styleId`).
- `structure`: zero new traits, generics, crates, modules, files or feature flags were introduced.
- `hygiene`: checked `git status --untracked-files=all` and both new tests. All tests run purely in memory with zero ad hoc or leftover temporary files in the worktree.
