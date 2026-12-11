# F-X357 pre-B1 unit-refusal fixture, pass 1

**Reviewed:** Immutable pre-B1 source packet `7d9ed5994f4043377db389c0677c97830ce505ff2ce34fcc3053a6644428c2bc`, all 10 members authenticated, and Native29 runtime `a928c0b35a1c527560826bda2cc28dafb371e5c0127a332ab4cb8747df68a4a0`, all 54 members authenticated. Frozen `styles.rs.after` is `642350f8d8a507730a5f52004e1d363bf8e5aef802d72b9c4dcaafa842069a25`. This is the requested source-backed fixture diagnosis, supplementing the separate whole-runtime assessment.

**Verdict:** 1 defect under existing Q1269, 0 smells, 0 nitpicks. No product-reader defect established.

## Defect

### D1, the proposed bad unit is not emitted at all

Worker357 `.claude/scratch/F-X357-preB1-unit-api-tests1-20261128/styles.rs.after:15760` inserts the unclosed opaque bytes with rank `u8::MAX`. The same frozen file at line 7057 defines `write_style_extras`, whose line 7064 stops before writing any entry with `rank >= before_rank`. The final drain at line 4436 passes `u8::MAX`, then line 4438 closes the style. Consequently this particular rank-255 entry is never written. Its presence in the model does not make the mandatory unit-reader input malformed.

The fixture does establish an actual modeled producer root at line 15764 and invokes the real qualifier at line 15768, but does not assert that its alleged bad bytes occur in the emitted unit or establish an independent mandatory-reader refusal. Runtime `.claude/scratch/F-X357-preB1-native29-results-20261128/BODY1.stderr:23` records the first assertion failure, with actual `[true, true, true]` at line 25 and expected `[false, true, true]` at line 26. `BODY1.RECEIPT.json:18` records actual exit 101. This is a fixture-premise failure, not evidence that the reader accepted those unclosed bytes.

Changing only the rank would still require a genuine refusal premise. Opaque preservation is not a strict whole-XML validator. Frozen `styles.rs.after:4014` routes unknown children through raw capture, and `crates/oxml-core/src/raw_xml.rs:314` permits capture to stop at EOF. Do not strengthen that shared reader or infer semantic refusal merely from a malformed opaque label.

## Bounded correction recommendation

For the three published-style schedules, retain the existing actual modeled roots and use a complete, namespace-qualified typed child whose existing mandatory decoder genuinely fails. A concrete source-backed candidate is `<w:uiPriority w:val='not-u32'/>` in an actually emitted extra slot below rank 255, such as rank 254. The conservative extras writer writes bytes directly at frozen `styles.rs.after:7067`. The real Style reader recognizes its scalar rank in the Empty-event branch at line 3666 and propagates the priority parse result at line 3676. `parse_style_priority` at line 7899 uses `parse::<u32>()` and returns `InvalidValue` on failure. The corresponding Start-event branch at line 3733 is also fallible. This does not require a new reader or changed validation policy.

Before expecting unit refusal, assert the complete child is physically present inside the actual unit, the original eligible modeled root is present, and the existing semantic reader returns the intended non-IO error under the actual styles-root bindings. Then retain the all-attempted, later-sibling qualification, no-reactivation and actual read-count assertions. The candidate is source-proven as a fallible path, not executed or claimed qualified in this review.

For the four direct style/default first-or-late schedules, use a complete known run-property input with a real fallible decoder, for example qualified `<w:sz w:val='not-number'/>` inside the actual `w:rPr` and, for defaults, its actual `w:rPrDefault` wrapper. Frozen `styles.rs.after:4580` calls `parse_style_rpr_with_styles` and line 4593 propagates its error. That helper retains the size attribute in the projection at line 5088 and invokes the real scoped run-property reader at line 5115. The immutable full-field product freeze `crates/rdocx-oxml/src/run_properties.rs:1245` recognizes the qualified size leaf and line 1251 propagates `RunMeasurement::decode`. Its line 828 uses fallible measurement parsing and line 840 propagates the result. Require the actual ordinary and observed Results before asserting refusal and fresh-sibling recovery. Do not assume the previous unclosed opaque direct inputs fail.

## Scope and remaining evidence

Exactly the first bad-position schedule entered and failed before its final case record. The other two positions and four direct first/late schedules remain unvisited. No unit-refusal, later-sibling recovery or four direct read-count qualification was earned by BODY1. The independent public alternate-buffer and writer bodies are assessed in `F-X357-native29-runtime-pass-1.md` and are not reclassified here.

No source, fixture, plan, runtime or shared state was changed. No Rust, product, target or executable was run. B1, full feature qualification, mutation sensitivity and final gates remain outside this pass.
