# F-298, Word drawings, pass 1

**Reviewed**: Working diff at `589526f89`, SHA-256 `d4e907d2e4883adfeee29f3fe2c27f320e781cb7938d8516e1447fa3df36a238`, 18 files, 2043 additions and 24 deletions. The final source identity incorporates the worker's native test-only Line and Path discriminator.
**Verdict**: 3 defects, 1 spec or HLD mismatch, 0 smells, 0 nitpicks.

## Defects

### D1, unchecked native and Python drawing coordinates exceed the Word range

`crates/rdocx/src/document.rs:1734`, `crates/rdocx/src/document.rs:1858`, `crates/rdocx/src/document.rs:59261`, `crates/rdocx-py/src/document.rs:767`, `crates/rdocx-py/src/document.rs:969`, `crates/rdocx-wasm/src/lib.rs:605`, `crates/rdocx-wasm/src/lib.rs:833`

Native and Python accept any signed 64-bit outer and child offsets. The checked stage copies these directly into `a:off` and `a:chOff`, while the shared transform writer emits the integers verbatim. For example, use a shape with a valid 1-EMU extent and `x = 2147483648`, or a group with the same `child_x`. Native and Python can publish offsets outside the Word range while WASM refuses them. Sufficiently large values also exceed the underlying OOXML range. The root drawing frame uses the legacy picture positivity check, so native and Python can also publish a `wp:extent` that exceeds the limit enforced by WASM and the new child extent guard. Exercise each admission path with the signed boundaries and the next value, checking that refusal leaves bytes and allocation of the next drawing ID intact. [Word and PowerPoint coordinate limits](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/4f890b34-61b8-4d22-beb7-77ac953e66a8).

### D2, attached ends are serialized but their site coordinates never reach the painted connector

`crates/rdocx/src/document.rs:1916`, `crates/rdocx/src/document.rs:2064`, `crates/rdocx-oxml/src/drawing.rs:3078`, `crates/rdocx-layout/src/engine.rs:24644`, `crates/rdocx/tests/regression_test.rs:443044`, `crates/rdocx/tests/regression_test.rs:443087`, `.claude/plans/F-298-design.md:123`

The validator evaluates the sibling preset's connection sites and keeps only their count. The writer emits the correct `id` and `idx` alongside an unrelated caller transform. The group reader reduces the connector to a shape, and layout paints the transform without any connection ends. The A1 fixture already exposes this. In child coordinates the line begins at `(30, 15)` on the first shape's bounding box and ends at `(60, 45)` outside both shapes. It declares a start on the second shape and an end on the first. Neither painted end can be at its declared site. Scaling the group preserves the discrepancy. The test validates the IDs and the extent of the diagonal independently and passes with both ends detached. Qualify actual attached coordinates with a scaled or flipped sibling and a free-end control, keeping the authored geometry and the resolved anchors consistent. The authentic straight Word receipt has no connections and cannot qualify this case. [DrawingML connection start](https://ooxml.info/docs/20/20.1/20.1.2/20.1.2.2/20.1.2.2.36/).

### D3, the typed Python run constructor promises calls it rejects

`crates/rdocx-py/python/rdocx/_rdocx.pyi:121`, `crates/rdocx-py/src/document.rs:818`, `crates/rdocx-py/src/document.rs:829`

The stub accepts `DrawingTextRun()`, `DrawingTextRun(None)` and `DrawingTextRun("text", kind="tab")`. Each call unconditionally raises `ValueError` in the installed implementation. The text variant requires a string. The two structural variants require no text. Express that split in the public signature or expose equivalent typed factory calls, then check text and styled control runs through the installed runtime and stub.

## Spec and HLD mismatch

### H1, the root group's translated outer frame is documented as a rendering input but has no effect

`docs/hld/08-rendering-spec.md:3919`, `.claude/plans/F-298-design.md:80`, `.claude/plans/F-298-design.md:132`, `crates/rdocx-layout/src/engine.rs:23462`, `crates/rdocx-layout/src/engine.rs:24705`, `crates/rdocx-layout/src/engine.rs:24750`, `crates/rdocx-layout/src/engine.rs:25248`, `crates/rdocx/tests/regression_test.rs:443070`

Changing only the outer `DrawingGroup.transform.x` or `.y` of the A1 root group changes the saved `a:off` and leaves the rendered origin unchanged. The layout callers use the `wp` frame's placement and extent, and the group compositor reads `a:off` only when a group is a child of another group. The local test checks the root offset in XML and checks scaled widths, so it cannot establish the promised translated rendering. Qualify the actual Word frame semantics and make the contract and discriminator agree. If `wp` owns root translation, distinguish it from nested `a:xfrm` translation in the HLD and exercise both.

## Checks with no additional findings

- The root WPS payload has no local `cNvPr`. Group-owned WPS children write their identity before the exclusive shape or connector branch. Root and nested WPG writers emit the proper sequence and serialize children in order. The checked publisher reopens and commits the staged physical story only after payload checks. The rich root box reuses the compatibility wrapper and shares its paragraph writer across both branches. The authentic header reference corroborates the two-branch rich paragraph structure. `crates/rdocx/src/document.rs:1965`, `crates/rdocx/src/document.rs:2017`, `crates/rdocx/src/document.rs:59237`, `crates/rdocx/src/document.rs:59295`. [WordprocessingShape](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/69190647-27d1-4890-8089-a8aca57becb9), [WordprocessingGroup schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/fbe733bf-85e2-46f9-b548-9292b44670ce).
- The Python tracked position and WASM generation token run before native publication. The cell fixtures exercise foreign position and invalid standalone endpoints before retry. Python constructors are on the public module. The npm guard associates each drawing factory and mutator with its own class, and the worker reported that the installed exact tarball and pinned Node public calls passed. `crates/rdocx-py/python/rdocx/__init__.py`, `crates/rdocx-py/src/document.rs:20867`, `crates/rdocx-py/tests/test_core.py:30301`, `crates/rdocx-wasm/src/lib.rs:121`, `crates/rdocx-wasm/src/lib.rs:1414`, `scripts/sprint_workflow.py:170`, `scripts/test_sprint_workflow.py:9098`.
- Whitespace is clean. Git reports no stray untracked file at the reviewed freeze. No additional panic, structure or hygiene finding. Final Word differential and integrated wheel and browser qualification remain open.
