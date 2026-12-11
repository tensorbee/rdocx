# Microscope Review, F-X358, All Aspects, Pass 1

**Scope**: Working tree diff on `work/f-x358-gemini` against base `bcf558cdd` (28 files changed, 5521 insertions, 1116 deletions).
**Contract**: `.claude/plans/F-X358-design.md`, `docs/hld/03-architecture.md`, `docs/hld/04-opc-and-packaging.md`, `docs/hld/08-rendering-spec.md`, `docs/hld/10-bindings-spec.md`, `docs/hld/14-development-backlog.md`.
**Summary**: 3 defects, 2 smells, 0 nitpicks.

## Defects

### D1, Enclosing locked field not checked before no-op shortcut or font load (`correctness`, `contract`)
- **Location**: `crates/rdocx/src/document.rs:11641-11670` and `crates/rdocx-oxml/src/text.rs:21419-21438`
- **Issue**: `compute_ruby_property_update` checks `field.locked() == Some(true)` only on the selected field returned by `CT_P::current_field_with_outer_chain`. When `field_index` selects an unlocked nested field inside a locked enclosing ancestor field, an equal-value `Some` request takes the early `Ok(None)` shortcut instead of refusing, and a `None` or partial request constructs `FontManager` before `install_ruby_property_update` rejects the enclosing lock.
- **Required fix**: Propagate enclosing lock status from `CT_P::current_field_with_outer_chain` and refuse locked selected or enclosing fields in `compute_ruby_property_update` before both the no-op shortcut and any font loading.

### D2, HTML emitter double-wraps outer run formatting around `<ruby>` (`correctness`, `ooxml`)
- **Location**: `crates/rdocx-html/src/emitter.rs:410-444`
- **Issue**: `emit_run` handles `RunContent::Ruby` after opening outer run formatting tags via `emit_run_start(out, Some(&properties))` and also passes `properties` through `child_context` into recursive `emit_run` calls for `base_runs` and `ruby_text`. An outer bold or styled run emits duplicate wrapper tags around both `<ruby>` and its inner runs, and an explicit inner `bold: Some(false)` cannot close the outer `<strong>` wrapper.
- **Required fix**: Dispatch `RunContent::Ruby` alongside `RunContent::Field` before `emit_run_start`, closing any open `wrappers` first, so child `emit_run` calls apply merged effective properties once and honor inner overrides.

### D3, Incomplete ruby scan misses noncontiguous ordered field results (`correctness`)
- **Location**: `crates/rdocx/src/document.rs:11131-11145`
- **Issue**: `run_needs_ruby_completion` checks `field.cached_result_runs().is_some_and(runs_need_ruby_completion)` for `RunContent::Field`, while `complete_runs_rubies_in` walks `field.cached_ruby_with_outer_chain(idx)`. A field holding a noncontiguous `ordered_result` returns `None` from `cached_result_runs()` even when `cached_ruby_with_outer_chain` exposes an incomplete ruby.
- **Required fix**: Drive the `RunContent::Field` check in `run_needs_ruby_completion` from `field.cached_ruby_with_outer_chain(idx)` so the read-only gate and the mutating completion pass agree on every field shape.

## Smells

### S1, Unused dead location binding in regression test (`tests`)
- **Location**: `crates/rdocx/tests/regression_test.rs:45276-45279`
- **Issue**: `fx358_run_owned_ruby_keeps_physical_items_and_base_edits` constructs `let loc = ContentLocation::new(...)` and immediately discards it with `let _ = loc;`.
- **Required fix**: Remove the unused binding and assert meaningful wrapped-owner checks directly.

### S2, Missing test discriminators for REF copy, legacy raise edit refusal, locked field refusal, and scalar retirement (`tests`)
- **Location**: `crates/rdocx/tests/regression_test.rs:45282-45507` and `crates/rdocx-oxml/src/ruby.rs:1347-1468`
- **Issue**: Current tests do not yet cover end-to-end Native `REF \f` copy of a fresh incomplete ruby, legacy `hpsRaise > 32767` equal-value no-op versus edited refusal through `Document::set_ruby_properties`, direct and enclosing locked-field refusal in `Document::set_ruby_properties`, HTML outer-bold with inner unbolded ruby base, or `replace_ordered_result_text` retiring a whole `RunContent::Ruby` and refusing when a locked descendant field lives inside `rt` or `rubyBase`.
- **Required fix**: Add concrete tests covering each of these discriminators inside the existing `rdocx-oxml` and `rdocx` test modules.

## Nitpicks

Zero findings.

## Clean Aspects

- **Panics**: Zero findings. Every non-test `.expect()` in the diff is guarded by an immediate preceding presence check on the same value, and all untrusted XML input paths return `Result`.
- **Structure**: Zero findings. No new trait, generic parameter, dynamic dispatch, crate, or module was introduced.
- **Hygiene**: Zero findings. No ad hoc untracked files exist in the worktree or `.claude/scratch/`, and no added test leaves temporary files on disk.
