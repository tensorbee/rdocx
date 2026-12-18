# F-X242, all aspects, pass 2

**Reviewed**: `work/f-x242-codex` at Base `63d94cc84a2bdd52c47813d37fa2bae2b415e69d`, canonical plan revision `58248b7a4`. The frozen tracked diff covers ten files with 2120 insertions and 76 deletions. Its independently verified binary diff SHA-256 is `374f47b650fa49d057b02e52163c288e3426a567a8ac41b5a5cd9702591cb809`.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None. D1, D2 and D3 are resolved.

- D1. Ordinary row paint and truly split fragments retain the unscoped occurrence. A table heading replay captures its form scope before entering the loop, so the rows of a multi-row control in that replay share one occurrence. The existing annotation scope still advances per qualifying row. Form sidecars carry the replay scope through paint layers and leaf traversal. Final aggregation distinguishes replay scopes on one physical page and resets their namespace at a new physical page. Repeated section furniture retains its separate per-page path. The single-heading fixture exercises two distinct column copies on page one, later-page copies and a separate two-page split in the same document. The multi-row behavior was traced in source. `crates/rdocx-layout/src/paginator.rs:1949`, `crates/rdocx-layout/src/paginator.rs:1975`, `crates/rdocx-layout/src/paginator.rs:2510`, `crates/rdocx-layout/src/block.rs:1697`, `crates/rdocx-layout/src/engine.rs:2793`, `crates/rdocx-layout/src/engine.rs:2895`, `crates/rdocx-layout/src/engine.rs:41398`.
- D2. The paragraph budget charges all three form vector allocations and their shared owners. The page budget charges form line and path allocations and their shared owners. The shared calculation counts capacity of source spans, names, values, labels and options with checked arithmetic, and counts one Arc payload per actual alias set within each carrier. With identical visible text and shared owner geometry, increasing label capacity from 32 to 4096 bytes increases both reported totals by 4064 bytes. `crates/rdocx-layout/src/block.rs:240`, `crates/rdocx-layout/src/block.rs:282`, `crates/rdocx-layout/src/block.rs:431`, `crates/rdocx-layout/src/block.rs:1092`, `crates/rdocx-layout/src/block.rs:2812`.
- D3. The new fixture requires free combo text outside its choice list. A real metadata edit removes the same control's placeholder flag while leaving the painted text unchanged. The held snapshot keeps the empty field value, while warm, fresh and reopened layouts agree on the new value, name and geometry. The fixture passed before the fixes and supplies previously missing coverage. `crates/rdocx-layout/src/engine.rs:41456`, `crates/rdocx-layout/src/engine.rs:41478`, `.claude/scratch/F-X242-progress.md:89`.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- The frozen worker receipt records D1 and D2 semantic failures before repair, followed by all 12 focused cases passing. The existing decorated furniture and field substitution control passed after the final production edit. The last test fixture change only addresses a lint. Scoped strict Clippy, format, diff, prose and skill sync checks passed. No build or test was run during this review. `.claude/scratch/F-X242-progress.md:85`, `.claude/scratch/F-X242-progress.md:89`, `.claude/scratch/F-X242-progress.md:111`.
- Final PDF structure and viewer behavior, PDF conformance, deterministic hash and golden results, packaging and WASM remain in the integrated gate. This microscope qualifies the provider diff for the scoped handoff. `.claude/scratch/F-X242-progress.md:119`.

## Not found

No new correctness, panic, OOXML write-order, structure or hygiene findings. Working untracked review records and the ignored sprint progress receipt are expected. The isolated Cargo target belongs to the active verification lane.
