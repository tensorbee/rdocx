# F-303 integration fixture review, pass 1

**Reviewed**: Detached Base `0bd86b8b03b41c1a196970e9fa8501f9fceb834f`. Five existing test-source files, 11 insertions and 11 deletions. Binary diff SHA-256 `c921a64a213a12ce6a44d81289bf9910f3b7699b02caf63a197584dd7a9b08c7`.
**Verdict**: PASS. 0 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

None.

## Spec/HLD mismatches

None. The approved composed layout contract distinguishes supported choices from preserved fallback and unresolved targets. The existing drawing selector resolves each Requires token in scope at its Choice and admits known namespace URIs. The seven affected fixtures now supply qualified capabilities, keeping the existing assertions and production consumer intact. `.claude/plans/F-303-design.md:28`, `docs/hld/12-testing-strategy.md:6352`, `crates/rdocx-oxml/src/drawing.rs:1420`, `crates/rdocx-oxml/src/drawing.rs:1621`

## Smells

None.

## Nitpicks

None.

## Evidence

- The four SmartArt branches previously used an undeclared dgm14 token. They now require the qualified DiagramML namespace. Existing positioned assertions still distinguish a resolved modern drawing that suppresses VML from an unresolved inline or anchored drawing that retains it. The following text-box provenance assertions also remain. The tracked picture fixture now qualifies the PictureML capability at its Choice and still requires one insertion mark. `crates/rdocx-layout/src/engine.rs:79365`, `crates/rdocx-layout/src/engine.rs:79446`, `crates/rdocx-layout/src/engine.rs:79565`, `crates/rdocx-layout/src/engine.rs:82995`, `crates/rdocx-layout/src/engine.rs:83015`
- The ordinary reopen and sibling-scope fixtures bind the formerly missing WPS capability at the Choice. Reopen still inspects recorded drawing work and the preserved source span. The sibling case still compares exact retained XML and excludes unrelated namespace bindings. For direct versus selected drawing equality, the distinct shape alias supplies the same WPS capability while preserving the drawing's own xmlns:wps declaration. The first remediation attempt used the same prefix in both scopes and exposed the exact-XML assertion. The revised alias retains that assertion and the field and whitespace checks. `crates/rdocx-oxml/src/document.rs:40384`, `crates/rdocx-oxml/src/document.rs:40401`, `crates/rdocx-oxml/src/drawing.rs:6863`, `crates/rdocx-oxml/src/drawing.rs:7293`
- The header fixture still checks exactly one active watermark representation and continued fallback after a foreign Choice or drawing-owner rebind. The legacy run fixture requires the already-declared PictureML namespace for the actual inline picture. Its separate known Word extension Choice contains no renderable drawing and retains the VML fallback, which independently distinguishes payload admission from prefix resolution. `crates/rdocx-oxml/src/header_footer.rs:1747`, `crates/rdocx-oxml/src/header_footer.rs:1762`, `crates/rdocx-oxml/src/text.rs:77980`, `crates/rdocx-oxml/src/text.rs:77990`
- The canonical `workspace-host-replay.log` records the original six failures. The first remediation replay also exposed the legacy fixture's unbound capability. All seven named cases pass in the revised `target/s100-final-gates/f303-choice-fixture-green-v2.log`. Both recorded library suites completed without failures. The fixtures create no new files during execution, and the local build and logs serve the active integration gate. The full integrated gate and separately reviewed watermark and chart product changes remain outside this pass.
