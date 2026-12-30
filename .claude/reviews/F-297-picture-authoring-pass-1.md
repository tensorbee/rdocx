# F-297, picture authoring, pass 1

**Reviewed**: Working diff at `5738bd90f`, 25 files, 1986 additions and 122 deletions. Included the `PictureFill` stub repair and the Word WASM documentation edits. Compared the canonical scope addition at `1d70e5793`.
**Verdict**: 6 defects, 1 spec or HLD mismatch, 0 smells, 0 nitpicks.

## Defects

### D1, authored outline styles disappear during picture rendering

`crates/rdocx-layout/src/engine.rs:23179`, `crates/rdocx-oxml/src/drawing.rs:3361`, `crates/rdocx-oxml/src/drawing.rs:3412`, `crates/rdocx-oxml/src/drawing.rs:3490`

The public picture appearance accepts gradient and pattern paint inside a line, plus cap and join choices. The Word projection recognizes the gradient and pattern branches only outside the line and reads just the width from the line start tag. The painter requires a solid outline color and supplies its default cap and join. A transparent image with a gradient border reopens with the requested XML but has no border in the deterministic raster. A solid dashed border with a round cap or bevel join renders with the defaults. Prove the corresponding positioned stroke paint, cap and join for an authored picture after reopen.

[DrawingML outline child and attribute contract](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.outline)

### D2, an explicitly nonrotating shadow rotates with the picture

`crates/rdocx-oxml/src/drawing.rs:2623`, `crates/rdocx-layout/src/engine.rs:23235`, `crates/rdocx-layout/src/engine.rs:23271`, `crates/rdocx-layout/src/engine.rs:29375`

The renderer projects blur, distance, direction and color, then places the shadow under the same transform as the picture. It discards `rotWithShape`, so explicit false and true have identical positioned results. Author a quarter-turn picture with a positive horizontal shadow offset and compare the two branches. The false branch should stay horizontal while the picture rotates. Scale, skew and alignment also lack an effect projection even though the shared authoring model carries them. The existing local shadow check only establishes that some group has the effect. Preserve an omitted-style control for the existing crop and transform path.

[DrawingML outer-shadow transform contract](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.outershadow?view=openxml-3.0.1)

### D3, native insertion can publish a colorless outer shadow

`crates/rdocx/src/document.rs:1077`, `crates/oxml-drawing/src/effect.rs:225`

`PictureAppearance { outer_shadow: Some(CT_OuterShadowEffect::default()), .. }` reaches the shared writer, which emits `<a:outerShdw/>` for the empty effect. The modeled OOXML element requires one color choice. The Word picture parser accepts the empty element as black, so reopening through the same model permits publication. The checked native authoring route needs a concrete color or an atomic refusal while imported raw effects continue to round-trip.

[Open XML SDK outer-shadow validator contract](https://github.com/dotnet/Open-XML-SDK/blob/main/test/DocumentFormat.OpenXml.Tests/ofapiTest/OpenXmlValidatorTest.cs)

### D4, shadow radius and distance have different Office bounds across bindings

`crates/rdocx/src/document.rs:1077`, `crates/oxml-drawing/src/effect.rs:526`, `crates/rdocx-py/src/document.rs:691`, `crates/rdocx-wasm/src/lib.rs:758`

WASM refuses radius or distance above `i32::MAX`. Native and Python delegate directly to the generic DrawingML serializer, which accepts the larger standard coordinate limit. An authored radius of `2147483648` EMUs can therefore reach native or Python output even though Word restricts these positive coordinates to `2147483647`. Use one checked authoring range and exercise the upper bound and atomic over-bound refusal.

[Word and PowerPoint positive-coordinate limit](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/518012eb-e873-4507-8119-2c51bf1081ed)

### D5, the local controls leave required owner and generation branches unproved

`crates/rdocx/tests/regression_test.rs:442406`, `crates/rdocx/tests/regression_test.rs:442568`, `crates/rdocx-py/tests/test_core.py:30234`, `crates/rdocx-wasm/src/lib.rs:1025`, `crates/rdocx-wasm/src/lib.rs:1130`, `.claude/plans/F-297-design.md:220`

The three native cases use a body paragraph. The Python and WASM cases use cells, so the named native case never establishes A-B1 on the matching cell or header. The refusal case supplies a bad body run index and does not reach the new comment-owner guard. The WASM case checks an empty cell, a foreign token and a token invalidated by insertion, but supplies no nested accepted-run boundary, no reuse of the same token after an unsuccessful insertion on its issuing document, and no success after re-enumeration. Those cases discriminate the ownership and token paths that A2, A4 and A-B1 put in the scoped gate.

### D6, package inventory flattens different owner classes into one method set

`.github/workflows/ci.yml:733`, `scripts/sprint_workflow.py:4249`, `crates/rdocx-wasm/src/lib.rs:244`, `crates/rdocx-wasm/src/lib.rs:595`, `crates/rdocx-wasm/src/lib.rs:732`

Both release package checks collapse all .d.ts class methods into one set of bare names. Removing `WasmPictureLine.setFill` still leaves `WasmPictureAppearance.setFill` in that set. The paragraph getters and the opaque position class also have no distinct entry in the enforced inventory. Compare the named class and member together and exercise the new authoring surface through the installed Node and browser artifacts at their planned verification boundary.

## Spec or HLD mismatch

### H1, current authoring evidence is filed in the historical S82 issue table

`docs/hld/12-testing-strategy.md:5290`, `docs/hld/12-testing-strategy.md:5309`

The S82 closure ledger declares four GitHub issue columns. The new F-297 row has three cells, treats an F-ID as an issue, and places pending qualification text under live issue state. Put the current local discriminators and pending integrated gates in the rendering or authored-picture test strategy section.

## Smells and nitpicks

Zero smells and zero nitpicks.

## Other observations and pending checks

The inspected ordinary path stages media, owner relationship, drawing ID, paragraph insertion and occurrence lookup before publishing. The new style writer delegates transform, geometry, fill, line and effect sequence to `CT_ShapeProperties`. The no-appearance branch retains the historical writer route. The repaired `PictureFill` stub uses the existing factory-only constructor convention. `git diff --check` passed. The three reported local native tests establish their named controls subject to the coverage findings above. This review did not rerun them.

The worker plan has not yet adopted the canonical DOCX-064 HLD impact and risk rider from `1d70e5793`. Carry that approved clarification into the handoff. Reconcile the capability row and run its owner and classification assertions at the first completion boundary. Installed Node and browser, final wheel and package validation, the native Word geometry and raster comparison, and the integrated gate remain pending.
