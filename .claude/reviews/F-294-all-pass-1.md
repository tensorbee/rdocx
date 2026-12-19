# F-294, all aspects, pass 1

**Reviewed**: Working diff on `work/f-294-codex` at `6cd12e4ab2c95d7915ecb86d7cc6cfa984cc55ab`. Eleven files, 900 insertions and 33 deletions. Diff SHA-256 `4288c64b68fb5b58494a542c516960d299c8d09c73cbbbe18ac11d690203762f`.

**Implementer**: Codex, F-294 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1, the permission inventory recognizes Word-looking markers inside opaque XML

`crates/rdocx/src/comments.rs:252`

The scan checks the namespace of the marker and excludes a short list of hidden Word ancestors. It never requires an admitted container path. A Word-named permission marker under a foreign opaque element therefore acquires a story identity, reserves an ID, and can become a checked selection. The source span lookup for move and remove at `crates/rdocx/src/document.rs:54568` also lacks that ownership test. Its marker ordinal and physical selection need to agree with the inventory.

I confirmed the inventory error through the new Python entry point on the exact installed wheel, using ordinary unprotected packages. An unrelated addition allocated ID 0 in a clean paragraph. A qualified dual-principal pair directly in another paragraph correctly reserved ID 0. Placing the same bytes under a foreign opaque ancestor incorrectly reserved ID 0 as well. A lone Word-looking marker inside that foreign ancestor made an unrelated addition refuse with an unmatched-start error and unchanged package bytes. The foreign subtree should remain outside the range inventory in both cases. Require a consistent admitted ancestor path for inventory and marker span selection. Keep qualified direct and SDT controls and exercise both preservation of the foreign subtree and unrelated successful authoring.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- **A294-1.** The three actual original tests failed at Base. The exact named GREEN covers the added group vocabulary, one-principal checks, related-story and nested locations, pair identity and refused writes. The exact installed Python test confirms the unchanged loose writer's arbitrary XML-valid group, the new signature and defaults, and atomic foreign-owner refusal. The independent qualified-versus-opaque endpoint probe identifies D1.
- **A294-2.** Recomputed all three regenerated input hashes and all three Word output hashes from the files recorded in `/private/tmp/rdocx-s99-word-terminal.rdXShb/rdocx-native-permission-results.json`. Word preserved paired metadata, active mode and the legacy field in all three. The read-only group control edited the permitted range. The forms control changed only its field. The nonmatching named editor produced no edit and the saved bytes match its input. The separate local test checks preservation of existing settings and form payload, and four adjacent controls passed. No product enforcement or settings implementation changed.
- **A294-3.** The exact Rust regression verifies both lexical IDs, both principals, prefixed endpoint metadata, displaced markers and source bindings through direct and inline SDT paragraph replacement, move, save and remove. Checked dimension controls refuse a narrower grid, a body destination and a short range, and retain both column attributes on an ordinary full-row span. Related markers move only within their original part when carrying a relationship. D1 is a separate admission error before those checked paths.
- The actual named GREEN had three passes and the adjacent run had four. Affected strict Clippy, the installed binding regression and its strict typing witness passed. The exact wheel used for the independent probe has SHA-256 `d6babd69bd6600bd55adb85b1910a8cbe37d7599ff55a6e853e67dc41bef8a2d`. Integrated gates remain due. HLD 02 capability reconciliation is assigned to the integrator under the canonical plan.

## Not found

- **Correctness and contract.** No other issue identified in the scoped stale and foreign owner, ordinary column interval, dual-principal handling, legacy group compatibility, or settings composition cases.
- **Panics.** No additional reachable panic identified in checked paired spans or destination geometry.
- **OOXML.** No additional namespace or child-order issue identified for qualified positive endpoints. D1 concerns authority under opaque ancestors.
- **Tests and structure.** The named tests distinguish the Base failures. An opaque-owner pair and singleton belong in the next discriminator. No additional unused abstraction identified.
- **Hygiene.** The inspected worktree had no unrelated untracked files. The temporary source-built and Word files support the active native and review evidence. New repository tests use in-memory packages.
