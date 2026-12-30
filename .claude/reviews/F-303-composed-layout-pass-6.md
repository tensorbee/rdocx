# F-303 composed Word layout microscope pass 6

**Reviewed** the localized SmartArt relationship remediation in the 13-file working diff with 433 insertions and 32 deletions from `691cf414199473ffd750a1e71958cec770b9a82e`. The tracked binary diff SHA-256 at entry and exit was `4f90a34d237fd4e40865b671c767a659644c6191f06387b3b0f533c36840dcc9`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks in this localized pass. The combined native Word comparison remains open.

## Pass 5 finding

D1 is closed. The layout role reader decodes the effective URI for its Relationships attribute and the enclosing DrawingML and DiagramML nodes before matching expanded names. The shared decoder also retains Choice namespace behavior. This does not change the existing data role path or raw subtree retention. A second equivalent role is still ambiguous after normalization. A foreign role does not qualify the layout. `crates/rdocx-oxml/src/drawing.rs:1621`, `crates/rdocx-oxml/src/drawing.rs:1680`, `crates/rdocx-oxml/src/drawing.rs:1711`, and `crates/rdocx-oxml/src/drawing.rs:6483`

The retained RED log records the prior implementation failing the same paint and following-text comparison that passed on the frozen diff. The working regression separately compares the literal alias and escaped alias to the ordinary qualified footer, and the foreign alias to the unqualified footer. The parser test refuses duplicate expanded attributes even when one alias uses an encoded URI, while still resolving the original data role. It also refuses ambiguous repeated relationship elements. `crates/rdocx/tests/regression_test.rs:446341`, `crates/rdocx/tests/regression_test.rs:446399`, `crates/rdocx-oxml/src/drawing.rs:9543`, `/private/tmp/rdocx-s100-f303-evidence/diagram-inline-uri-red.log:17`, and `/private/tmp/rdocx-s100-f303-evidence/diagram-inline-uri-green.log:14`

## Related controls

The physical owner remains the authority for the selected layout edge and its type. The same layout ID in distinct header and footer owners remains independent. The direct paragraph and cache prerequisites remain in place for the spacing rule, and the table and unrelated layout controls keep their prior positions. Package bytes remain stable across layout. I independently verified the exact held-out candidate PDF is byte-identical to the Pass 5 product PDF that matched the four direct native paint and following-text observations. The exact-diff native replay also records unchanged table placement. The bound parser, scoped Clippy, and WASM check passed. No superseded one-shot files were needed to establish this result. `crates/rdocx/src/document.rs:87557`, `crates/rdocx-layout/src/engine.rs:23573`, `crates/rdocx/tests/regression_test.rs:446391`, and `/private/tmp/rdocx-s100-f303-evidence/diagram-inline-uri-native.log:4`

## Final acceptance

The local relationship and native spacing controls verify this focused rule. A2 and the native integrated portion of A-B1 remain open for combined whole-page placement and paint. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
