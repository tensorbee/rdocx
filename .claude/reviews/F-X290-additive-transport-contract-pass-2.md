# F-X290, additive transport contract review, pass2

**Reviewer**: Codex Root, independent of proposal author.
**Verdict**: 0 contract defects, 0 smells, 0 nitpicks in this affected contract review. No production implementation or runtime was reviewed or executed.

Root read revision2 completely, compared it with revision1 and rechecked the actual two shaping owners and locked HarfRust buffer surface. Revision2 SHA256 is ae3d92a62d604ca9e79cba23c3ea2a079b508a35853d11f31a7dbf082e10a970. The original pass1 finding and proposal remain immutable. This report supplies contract review, not canonical adoption, implementation approval or feature completion.

## D1 disposition

Pass1 D1 is closed at the proposed callable-contract level. The helper now receives the exact pushed text in addition to the physical font and initialized buffer at `.claude/reviews/F-X290-additive-transport-amendment-proposal-2.md:88`. The two private producers construct a fresh single-push buffer from their identical borrowed text argument at `crates/oxml-layout/src/font.rs:3381` and `:3463`. Their next operations set or guess request properties, without changing the input sequence. Therefore the proposed caller can supply the required observable fact without reading opaque HarfRust storage.

The finite ASCII-letter/space subset at proposal2`:96` proves the text boundary through standard-library operations. It additionally requires the actual buffer properties and complete physical font admission. It does not substitute source text for backend state. The same-face mixed Greek discriminator at proposal2`:146` rejects the old selected-script-only mistake while requiring real positive Carlito activation. The locked getter and first-strong-script behavior remain as described by pass1. These are source facts and required future tests, not executed shaping observations.

## Preserved contract and outstanding proof

The affected diff preserves the six additive or visibility-promoted Rust surfaces, unconfigured defaults, unchanged LayoutInput, exact settings uncertainty table, first-error ordering, changed-policy invalidation and donor-policy checks before taking retained work. Original callers, HLD worklist and physical-table proof remain unchanged. Every source/evidence pin listed by revision2 was independently hashed and matched at review time.

No new finding arose from this affected review. Implementation must still demonstrate exact pushed-text binding at both real owners, complete checked font metadata admission, old-route equivalence, positive activation, retained/held/transfer lifecycle and actual public consumer behavior. Complete metadata admission cost is unmeasured and has no performance credit. No capability cache, dependency or new production error is authorized.

This finite stage cannot close the original superscript or saved-line failures. Every original F290 acceptance criterion and final qualification debt remains. Root must separately adopt the precise canonical amendment before source edits, and resource scheduling and ordinary feature claims remain required. Return control to the orchestrator.
