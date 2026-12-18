# F-X242, all aspects, pass 1

**Reviewed**: `work/f-x242-codex` working diff at Base `63d94cc84a2bdd52c47813d37fa2bae2b415e69d`. Ten tracked files, 1813 insertions and 62 deletions. The binary diff SHA-256 independently matches the frozen progress receipt `15b4c149e5c2e87f0e98b2f3af4172ffdfdd6f4c0ab6645217191fb8e39d64b4`. The effective plan is canonical revision `58248b7a4`.
**Verdict**: 3 defects, 0 smells, 0 nitpicks.

## Defects

### D1, repeated table header widgets become a split body occurrence

`crates/rdocx-layout/src/paginator.rs:1961`, `crates/rdocx-layout/src/block.rs:1798`, `crates/rdocx-layout/src/engine.rs:2793`, `crates/rdocx-layout/src/engine.rs:2888`

The paginator paints a complete copy of a repeatable table header row on following pages. Its repetition scope only changes existing annotation ownership. The form aggregation key uses the paragraph owner and run identities from the original row. It separates resulting fragments into complete occurrences only for WordStory header/footer parts. A body table exercising normal header repetition therefore publishes a single multi-page occurrence for one control that appears completely on every page. This makes the result indistinguishable from the genuine split that downstream must refuse. Use a two-page body table with a form in its repeatable heading row and a separate form spanning a real page boundary as the discriminator. The repeated field needs two single-page occurrences and the split field one multi-fragment occurrence. The current header test uses a section header and the table test is one page. `crates/rdocx-layout/src/engine.rs:41327`, `crates/rdocx-layout/src/engine.rs:41464`.

### D2, form sidecar allocations evade retained-cache accounting

`crates/rdocx-layout/src/block.rs:219`, `crates/rdocx-layout/src/block.rs:247`, `crates/rdocx-layout/src/block.rs:346`, `crates/rdocx-layout/src/block.rs:1007`, `crates/rdocx-layout/src/engine.rs:10217`, `crates/rdocx-layout/src/engine.rs:10942`

The existing checked budget counts paint structures and sidecar payloads. The new paragraph paint owner vectors are counted only by their inline Vec headers. Their backing allocations and the Arc-owned current value, options, labels, names and source ranges are omitted. The page paint budget adds the form line vector and each path, with the same omission for the Arc-owned data. Both owners participate in restart cache accounting. Form labels and choices can grow without changing visible glyphs or the number of owners. Compare two paint carriers with identical geometry and owners, where only the heap capacity of a retained choice label or field value increases. The reported retained byte count must increase accordingly. Budget the new allocations with the same checked saturation and sharing policy as the existing cache.

### D3, the focused gate omits approved editable-combo and snapshot controls

Canonical `.claude/plans/F-X242-design.md:47` and `.claude/plans/F-X242-design.md:57`, `crates/rdocx-layout/src/engine.rs:41600`, `crates/rdocx-layout/src/engine.rs:41724`, `.claude/scratch/F-X242-progress.md:45`

The nine named tests cover noneditable choice, literal placeholder discrimination, legacy reopen, and the listed geometry cases. The modern fixture does not instantiate an editable combo. The placeholder fixture compares different controls in one immutable source. Its assertions cannot catch stale field values after editing and reopening the same owner. Add an editable combo with a literal value outside its choice list and compare the retained old snapshot with a fresh and reopened layout after changing the flagged placeholder to a real value. The old snapshot should retain its old value and each new layout should agree on the current value and owner. Record these as current coverage gaps rather than treating the reported nine passes as full satisfaction of A242-2 and C2.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- The original compile failure proves additive API absence. The additive empty-provider baseline reached layout and failed the modern-value assertion. The progress receipt separately documents a semantic failure of the first split-block implementation. The recorded 9-case focused test and scoped strict Clippy result apply to the identified frozen diff. No additional test ran during this review. `.claude/scratch/F-X242-progress.md:16`, `.claude/scratch/F-X242-progress.md:31`, `.claude/scratch/F-X242-progress.md:45`, `.claude/scratch/F-X242-progress.md:56`.
- Traced row and cell owner registration, source rebind, sidecar validation, leaf walking, paragraph geometry and legacy read adapters. The tested transformed groups and owned decorations discriminate an adjacent same-text leaf as well as a wrongly retained run decoration. The empty fixture compares ordinary page elements with an equivalent control-free layout. `crates/rdocx-layout/src/engine.rs:41421`, `crates/rdocx-layout/src/engine.rs:41464`, `crates/rdocx-layout/src/engine.rs:41641`, `crates/rdocx-layout/src/engine.rs:41671`.
- Final integrated PDF structure, conformance, native viewer, deterministic hash, golden, packaging and WASM evidence remain pending. This provider review gives no final oracle credit. `.claude/scratch/F-X242-progress.md:59`.

## Not found

No additional panic, OOXML write-order, structural or hygiene findings. The updated property readers and legacy metadata extraction are source reads. No new fixture files or unrelated untracked worker files were found. The ignored progress receipt and isolated Cargo target support active sprint verification.
