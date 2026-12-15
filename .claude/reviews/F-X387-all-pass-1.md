# F-X387, all, pass 1

**Reviewed**: working tree diff in `work/f-x387-gemini` (`8 files changed, 1046 insertions(+), 62 deletions(-)`)
**Verdict**: 1 defect, 0 smells, 0 nitpicks

## Defects

### D1, Missing UTF-8 char-boundary validation before span slicing and replacement
`crates/rdocx/src/comparison.rs:24111-24120`, `crates/rdocx/src/comparison.rs:24796-24803`

`replace_span_elements` and `compare_complex_equal_paragraph` check `span.start < prev_end || span.end > len || span.start > span.end`, but do not verify `is_char_boundary(span.start)` and `is_char_boundary(span.end)` before slicing `&source[cursor..span.start]` or calling `output.replace_range(span.clone(), replacement)`. Guard both sites with `is_char_boundary` checks so any non-UTF-8-boundary span returns `Error::Other` rather than panicking.

## Smells

None.

## Nitpicks

None.

## Not found

- `correctness`: checked equal-content complex paragraph shortcut staging, single-pass child control error priority, diagnostic ordering (`paragraph -> run -> child-control`), transactional `leaf_publications` rollback, `compare_control_content` same-content `SdtContent::Run` dispatch through `compared_run_xml`, `GuardField::of` same-owner identical-property coalescing, and `outer_paragraph_control_spans` across `SourceSnapshots::paragraph`, `compare_granular_controls` and `compare_complex_paragraph`. No additional defects found.
- `contract`: checked `.claude/plans/F-X387-design.md` and all five HLD files (`03-architecture.md`, `04-opc-and-packaging.md`, `10-bindings-spec.md`, `12-testing-strategy.md`, `14-development-backlog.md`). Public signatures, options, defaults and outside-domain diagnostic behavior remain unchanged.
- `ooxml`: no OXML parser or serializer files were modified.
- `tests`: checked all `277` existing `rdocx::comparison::tests`, the four new `fx387_protected_formatting_*` suites covering `A1..A12`, `Q194` (`SB`/`SE`/`SM`/`MX`/`U`), `M14` (`3/5/9`) and `Q195` second-compare lifecycles, `wasm32-unknown-unknown` build, `49/49` hash harness entries and `7/7` golden PNG buffers.
- `structure`: checked `AGENTS.md` structural rules. Zero new traits, generics, crates, modules, files or feature flags were introduced, and `compare_complex_equal_paragraph` is outlined with `#[inline(never)]`.
- `hygiene`: checked `git status --untracked-files=all` and test bodies. All four new tests operate purely in memory with zero disk writes, and no ad hoc or leftover temporary files exist in the worktree.
