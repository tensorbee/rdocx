# F-X301 public Arc contract review, pass 1

Reviewer: Codex, independent of Cell's packet authorship. This pass audits the new three-field proposal. My earlier byte-owner investigation is an input, not additional independent review credit.

Verdict: 0 defects, 0 smells, 0 nits in the bounded declaration and consumer-migration proposal. This is not whole-story approval or an implementation, quota, output, memory or runtime result.

## Audited boundary and custody

Read the complete REPORT, source pins and all 369 navigation records. Authenticated all three manifest members and independently checked each navigation record against its actual source lines. All 50 unchanged source pins match. The remaining pin is design metadata, not product code.

- Packet: `/private/tmp/s961-f301-public-arc-contract-1`.
- MANIFEST SHA256: `0fab73f5e51a42768587c55ca917817a49183bccc793adad83fe4bf5afad9e33`.
- REPORT SHA256: `5369e72544ca02ce8b724aced60482270b3516e70b70cc51515cc03d91887156`.
- SOURCE_PINS SHA256: `9fabbb404ba263f70a426a2e875ac0989951c77fcad57607ec8d83cd767c8efd`.
- CONSUMER_SITES SHA256: `be10c58d1f049e99d9526eb5bb4b84deb860a92945f590a188cbb1f1ca24b8ab`.
- Inspected repository HEAD: `2c7b0057b7cdbf97ddd6450c38d70d7b2a3b09b2`, with Root-owned draft and metadata changes present. No clean-tree assertion.

F305's captured plan is 15,502 bytes with SHA256 `5811711973ade01830b9080f347ba74e85e772d4f81ffc29cef9f520b2f0b3ec`. Its current plan is 18,844 bytes with SHA256 `ad951cb19543ccf5c9fbc60ae30fbf01c159f3e1177f2a4ab81c7cee2713d8fa`. These are not exact matching bytes or an exact old prefix. Root identified the intentional parallel scheduling/error-order amendment. The current boundary remains prepared immutable input consumption and separately qualified temporary storage, not an F301 parallel lease. See `.claude/plans/F-X305-design.md:208` and packet `SOURCE_PINS.json:18`. No old pin was rewritten.

## Source conclusions

1. **Declarations and compatibility: no finding.** The exact proposed fields are layout `ImageData.data`, positioned `Image.data` and caller `FontFile.data`. Existing embedding `FontData`, embedded-font slices, renderer `MediaData`, HTML `ImageData` and OPC `Arc<Vec<u8>>` are correctly distinguished. Explicit Vec-to-Arc construction, byte borrowing, COW edits and resize replacement form a concrete Rust migration. This changes public Rust source compatibility and does not silently change Python tuples or defaults. See packet `REPORT.md:9`, `:13`, `:15`, `:50`, and actual `crates/rdocx-layout/src/input.rs:52`, `crates/oxml-layout/src/output.rs:370`, `crates/oxml-layout/src/font.rs:22`.

2. **Ingress, placement and output ownership: no finding.** The proposal records the remaining package-to-slice and facade conversion copies rather than calling them zero-copy. Actual Word extraction has separate main and related-story insertion branches. Pagination clones the selected payload or emits the same empty sentinel. The proposed tiled-picture sharing retains the existing metadata and tile-budget checks before construction. PDF/raster/SVG continue borrowing payload bytes without changing per-occurrence decode, allocation, geometry or object order. See packet `REPORT.md:25` through `:31`, actual `crates/rdocx/src/document.rs:52221`, `:52298`, `crates/rdocx-layout/src/paginator.rs:3773`, `:6264`, `:6375`, `crates/rpptx-render/src/lib.rs:1520`, `:1580`, `:1711`, and `crates/oxml-pdf/src/writer.rs:534`.

3. **Registry identity and held mutation: no finding.** Byte-content sort and probing preserve the current equal-byte coalescing rule, including differing MIME and the empty sentinel. Distinct Arc allocations still require value equality. COW and replacement controls retain the actual same-length font and watermark invalidation assertions, rather than deleting Vec mutation tests. See packet `REPORT.md:26`, `:42`, `:51`, `:57`, actual `crates/rdocx-layout/src/input.rs:161`, `crates/rdocx-layout/src/engine.rs:20486`, `:20509`, `:21514`.

4. **Caller fonts and F290: no finding.** The existing private caller loader can use fontdb's actual Binary source with an outer owner containing the Arc slice. Registration order, all collection faces, aliases and source priority remain observable. The selected-face materialization copy is expressly retained. The font rebuild clears loaded IDs and shaping state while retaining the configured F290 permission. Engine transfer separately checks permission and complete font/alias context. See packet `REPORT.md:34`, `:36`, `:42`, actual `crates/oxml-layout/src/font.rs:1542`, `:1645`, `:1746`, `:4245`, `crates/rdocx-layout/src/engine.rs:4227`, `:4292`, and locked `fontdb-0.23.0/src/lib.rs:195`, `:864`.

5. **Admission and accounting: no finding, explicitly unresolved.** Actual restart charging uses image capacity, child-vector capacity times the target enum size, and page-vector storage. Replacing those terms with slice length or a smaller enum charge is not authorized merely by Q08. The proposal correctly requires predecessor producer and target-layout evidence or a separately approved accounting policy. Logical per-occurrence quota and physical shared allocation remain different quantities. See packet `REPORT.md:40`, `:44`, `:61`, actual `crates/rdocx-layout/src/engine.rs:8355`, `:8360`, `:8372`, `:8387`, and `.claude/plans/F-X301-design.md:143`.

## Remaining boundaries

The packet does not close restart admission, renderer-wide sharing, selected-face owner recovery, derived decoder/export memo policy, actual copy/lifetime evidence or final output and memory qualification. Its explicit remaining-work boundary is consistent with the canonical draft. F286's failed LocalCell and BindingPieces observations and held All modes remain unchanged. No quota, new cache endpoint, retention allowance, F290 shaping rule or compatibility version is inferred from the approved migration direction. See packet `REPORT.md:44`, `:54`, `:55`, `:61`.

No source, canonical document or packet was edited. No product import, parser/font tool, build, test, decoder, render, native action or network request ran. Only source reads, static hash/line authentication and this private review write occurred. Review ends here.
