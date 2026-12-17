# F-X243, all aspects, pass 4

**Reviewed**: `work/f-x243-codex` working diff at Base `027453971`, seven tracked files, 2449 insertions and 101 deletions. Independently checked binary diff SHA-256 `1837e59e13a1d9aaa0088445d8556502dbca07f913cf1ff415103c2c4ed0c56a`, against canonical contract `738c52eac`.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1, an enclosing list mark can still carry trailing paint before its descendant Form

`crates/oxml-pdf/src/writer.rs:915`, `crates/oxml-pdf/src/writer.rs:1194`, `crates/oxml-pdf/src/writer.rs:2770`, `crates/oxml-pdf/src/structure.rs:205`, `crates/oxml-pdf/src/structure.rs:264`, `crates/oxml-pdf/src/structure.rs:423`, `crates/oxml-pdf/src/structure.rs:445`, `.claude/plans/F-X243-design.md:24`, `.claude/plans/F-X243-design.md:41`

Put a leading leaf, a nested Paragraph mark with its own leaf, and a trailing leaf inside one ListItem mark. Use a valid ListItem to Paragraph structure edge and anchor an empty widget before the Paragraph's leaf. The writer admits the nested marks and records a cut for the Paragraph alone. The splitter traverses the outer ListItem wrapper without splitting it, and the page stream puts both outer leaves in one LBody marked-content sequence. The routed LBody publishes one MCR at the leading leaf followed by the Paragraph child. Traversing those children reads the trailing ListItem paint before the Paragraph's Form. The repaired direct ListItem and separate-wrapper descendant cases remain useful controls. The descendant fixture currently emits the leading and trailing marks as two pre-separated siblings, so it cannot distinguish this enclosing input. Preserve both owners and their parent-tree mappings, leading and trailing paint, and the Form's actual place in the reachable structure. `crates/oxml-pdf/src/writer.rs:4115`, `crates/oxml-pdf/src/writer.rs:4120`, `crates/oxml-pdf/src/writer.rs:4212`.

This counterexample is source-derived. No test or oracle was executed in this review.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- The new regression genuinely failed on prior source at the missing leading LBody MCR and passed on the freeze. Independently matched both logs and the test binary to their SHA-256 receipts. The frozen batch lists all five passing local provider cases. The new regression checks the direct and descendant owners, LBody and Paragraph child order, the sibling LI role and parent-tree entry, page stream tag order and paint, and the Form's OBJR, annotation reference and parent key. `crates/oxml-pdf/src/writer.rs:4177`, `crates/oxml-pdf/src/writer.rs:4212`, `crates/oxml-pdf/src/writer.rs:4246`, `.claude/scratch/F-X243-progress.md:135`.
- The direct LI, separated descendant and ordinary list controls are consistent with production routing. Only ListItem ancestors of an actual Form gain routed page tags, LBody MCID ownership and ordered LBody children. The ordinary byte pin and the no-fields equality control remain applicable. The previous tests independently cover grouped and ungrouped Paragraph paint, tied anchors within one owner, geometry overflow and normalized tooltip fallback. `crates/oxml-pdf/src/structure.rs:93`, `crates/oxml-pdf/src/structure.rs:108`, `crates/oxml-pdf/src/structure.rs:177`, `crates/oxml-pdf/src/structure.rs:237`, `crates/oxml-pdf/src/writer.rs:3990`, `crates/oxml-pdf/src/writer.rs:4275`.
- Final pypdf and veraPDF PDF/A-2b, PDF/A-3b and PDF/UA-1, native Reader and Preview results, hash and pixel, WASM and packaging checks remain pending. The integrated replay and Word caller's anchor handoff remain pending. `.claude/plans/F-X243-design.md:45`, `.claude/plans/F-X243-design.md:74`, `.claude/plans/F-X243-design.md:85`.

## Not found

No additional geometry, tooltip, panic, OOXML, ordinary-route, compatibility or hygiene findings. The worker's untracked reviews, scoped Cargo target and diagnostic logs are retained sprint material. The Word parser and bindings have no changes in this diff.
