# F-X243, all aspects, pass 3

**Reviewed**: `work/f-x243-codex` working diff at Base `027453971`, seven tracked files, 2191 insertions and 56 deletions. The independently checked binary diff SHA-256 is `b7d3eb275eafb2a9cfacecf8837a666c826192655837a0ba7905253fcc71f453`. The contract revision is `738c52eac`.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1, direct list-item marks still read after their inline Form

`crates/oxml-pdf/src/structure.rs:160`, `crates/oxml-pdf/src/structure.rs:182`, `crates/oxml-pdf/src/structure.rs:197`, `crates/oxml-pdf/src/structure.rs:208`, `crates/oxml-pdf/src/structure.rs:219`, `crates/oxml-pdf/src/structure.rs:346`, `crates/oxml-pdf/src/writer.rs:1137`, `.claude/plans/F-X243-design.md:24`, `.claude/plans/F-X243-design.md:41`

The lower writer accepts a tagged page with a ListItem node directly marking two static runs and an empty widget anchored before the second run. The anchor resolves to the ListItem, and the page splitter provides two MCRs. The ListItem dictionary publishes its LBody first and then both MCRs. The LBody publishes the widget's Form. As a result the reader reaches the Form before both runs. Replacing the empty anchor with an owned middle value leaf reaches the same publication branch. A direct list mark is an admitted lower-writer input, and the ordinary structure writer already has a path to publish it. Word's main paragraph adapter gives numbered text its own Paragraph child, which is a compatible positive control for the separate path. Check both forms of list input. Assert the reachable order and correct page and annotation parent-tree entries while preserving the ordinary and no-widget list bodies.

This is a source-derived finding. The frozen test exercises a Paragraph owner. No direct-list test was run in this review. `crates/oxml-pdf/src/writer.rs:4013`, `crates/oxml-pdf/src/writer.rs:4075`, `crates/rdocx-layout/src/engine.rs:12872`.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- Both original Paragraph cases considered in D1 now exercise the middle boundary, with grouped and ungrouped paint. The fixed empty case uses the explicit original anchor, an anchor before the second run or after the first run at the same physical cut, and retained marked runs in stream order. The worker recorded the actual paused-state RED and the four-case fixed batch. The structure case covers ties within one owner, a separate page without marked content, and the missing, conflicting and outside-page failures. `crates/oxml-pdf/src/writer.rs:4041`, `crates/oxml-pdf/src/writer.rs:4075`, `crates/oxml-pdf/src/writer.rs:4134`, `crates/oxml-pdf/src/writer.rs:4186`, `.claude/scratch/F-X243-progress.md:66`.
- D2 and D3 remain resolved. Both derived f32 extents are checked before creating output, and one normalized tooltip supplies both field and structure serialization. A243-1 to A243-3 retain the local graph, split, appearance, encoding and embedding checks. A243-5 retains the low-level off-route comparisons and the worker's ordinary byte pin. `crates/oxml-pdf/src/writer.rs:706`, `crates/oxml-pdf/src/writer.rs:864`, `crates/oxml-pdf/src/writer.rs:973`, `crates/oxml-pdf/src/writer.rs:997`, `crates/oxml-pdf/src/writer.rs:4249`.
- Final pypdf inspection, veraPDF PDF/A and PDF/UA profiles, reader edit and reopen evidence, deterministic hash and pixel checks, WASM and packaging stay pending. The Word caller's anchor handoff belongs to F-X244. No build or external oracle ran in this review. `.claude/plans/F-X243-design.md:45`, `.claude/plans/F-X243-design.md:74`, `.claude/plans/F-X243-design.md:85`.

## Not found

No additional geometry, tooltip, panic, OOXML, ordinary-route or hygiene defects. The untracked review files, retained red and green logs, scoped Cargo target and staged oracle tools are active sprint material. The implementation leaves Word parsing and bindings outside this feature's diff.
