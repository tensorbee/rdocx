# F-X290, additive transport contract review, pass1

**Reviewer**: Codex Root, independent of proposal author.
**Verdict**: 1 contract defect, 0 smells, 0 nitpicks. No source implementation or runtime was reviewed or executed.

Root read the complete proposal SHA25618ba7c7676c911032cbf217887b08b5b7d707aba2658b51275578725c7253491 and checked relevant current Native settings and physical shaping owners. This bounded review retains the staged scope and every original F290 final obligation. It supplies no API adoption or implementation approval.

## D1. The proposed admission helper cannot observe its promised mixed-script boundary

The exact helper at `.claude/reviews/F-X290-additive-transport-amendment-proposal-1.md:88` receives only LoadedFont and UnicodeBuffer. The required predicate at `:92` excludes mixed script and requires actual Latin request admission. The locked HarfRust buffer has no public input-text or input-codepoint getter. Its tuple payload is crate-private at `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/harfrust-0.12.0/src/hb/buffer.rs:1836`. The public script getter at`:1938` returns the selected scalar script, not a proof that every input scalar belongs to it. The glyph_infos accessor at`:2054` belongs to the post-shape GlyphBuffer, not UnicodeBuffer.

This is a concrete distinction on the real ordinary path. `crates/oxml-layout/src/font.rs:3384` guesses segment properties. The locked implementation at buffer.rs`:805` selects the first strong script and stops. Therefore Latin text followed by a Greek strong scalar and an all-Latin string can have equal length, Latin selected script, LTR direction and no assigned language. The proposed helper cannot distinguish those actual input classes through its stated callable surface. This is an unexecuted source counterexample, not a shaped-result failure.

Close the signature and rule with an actual callable source of the exact text pushed into that buffer, or a precisely stated supported subset that the real caller can prove while still checking actual buffer/face properties. Do not use selected script alone, debug formatting, inaccessible internals, a family-name guess or post-shaping output as an unacknowledged replacement. State any dependency/subset consequence explicitly. Include the distinct all-Latin versus Latin-plus-Greek request control with identical nominal permission/context, alongside the required actual positive activation. No new dependency or broader eligibility is approved by this finding.

## Preserved boundaries

No additional defect was found within the inspected additive API/default, retained-state, transfer-before-take, uncertainty fallback, caller map and declared original-acceptance debt. Their implementation and first-error/resource correctness remain unverified. The Engine route remains a candidate, not an adopted API. Superscript and saved-line mechanisms remain open and no threshold, cache, source policy or final gate is waived.

The locked buffer source SHA256 is0cf428118c97ccbf42df304bd029bca258f2e74b0f51f2c11e579f443c85f091. Current FontManager source remains ec37e321714d850852c278af262ab0ff2bfe74dca1bd8df30a140690d29a4469. Original proposal bytes remain unchanged. Return control for a separate source-only proposal remediation and affected contract review before adoption.
