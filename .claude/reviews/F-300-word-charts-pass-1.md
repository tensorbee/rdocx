# F-300, Word charts, pass 1

**Reviewed**: Working binary diff from `25e14ec4abc807641fc06d48449c4f91def2bb3e`, SHA-256 `24dd3db27ae5f523002b8c5c8db19f0009b207458ce8b8aa4e72b17f6e78a7c0`. 21 tracked files, 2,077 additions and 176 deletions.
**Verdict**: FAIL. 2 defects, 1 spec/HLD mismatch, 0 smells, 0 nitpicks.

## Defects

### D1, measuring a note paragraph resolves charts from the main document

`crates/rdocx/src/document.rs:84626`, `crates/rdocx/src/document.rs:84726`, `crates/rdocx/src/document.rs:86165`, `crates/rdocx-layout/src/engine.rs:23000`, `crates/rdocx-layout/src/notes.rs:230`

The checked `Document::measure_content` consumer supplies a related scope for headers and footers only. Footnote and endnote chart maps use the physical part path as their scope. Whole-document note layout selects it in `NoteRegistry`. Measuring a checked note paragraph instead uses the default media registry, so the chart renderer queries the main document's unscoped relationship ID. It can measure a chart from the wrong part when the IDs coincide, or emit a placeholder and an incorrect unresolved-chart diagnostic when only the note part has that ID. The same path applies to a measurable item nested in a note part. Carry the note chart scope through checked measurement while retaining the existing picture and paragraph measurement policies. A focused discriminator measures a note paragraph containing a genuine local `rId1` and verifies that the measurement has no chart-resolution diagnostic. A body chart with that ID and a distinguishable number-format diagnostic tests cross-owner isolation.

The owner-local full-layout control and placement test exercise different entry points. The placement regression at `crates/rdocx/tests/regression_test.rs:444877` verifies note package graphs and does not measure the chart paragraph.

### D2, Python declarations expose constructions that the extension refuses

`crates/rdocx-py/python/rdocx/_rdocx.pyi:891`, `crates/rdocx-py/python/rdocx/_rdocx.pyi:904`, `crates/rdocx-py/src/document.rs:3797`, `crates/rdocx-py/src/document.rs:3834`

The new frozen snapshot `ChartOccurrence` is supplied by document operations. Its stub lacks the factory-only `__new__` declaration used by other snapshots, allowing a type-checked `ChartOccurrence()`. The insertion also moves the existing `@_final` from `Chart` to `ChartOccurrence`. The installed wheel refuses both `ChartOccurrence()` and a subclass of `Chart`. Retain `Chart`'s final declaration and mark the new occurrence as factory-only.

## Spec/HLD mismatches

### H1, the approved setter style wording conflicts with the implemented data-only editing policy

`.claude/plans/F-300-design.md:137`, `docs/hld/09-charts-spec.md:822`, `docs/hld/10-bindings-spec.md:6182`, `crates/rdocx-wasm/src/lib.rs:309`, `crates/oxml-chart/src/lib.rs:1151`, `crates/oxml-chart/src/lib.rs:1216`

The approved plan promises the setter argument carries the same supported styles. The chart HLD preserves surviving series formatting and the legacy shared writer restricts replacement to data. On the installed Node package, a valid palette or category-axis title produces an explicit error. Supplying a supported series color alone for the existing values succeeds and returns byte-identical output. The binding HLD states that the setter uses the same data conversion and gives callers no boundary for the effect of those fields. Resolve the approved contract and binding wording, including intentional refusal or preservation of supplied appearance fields. Expanding the established shared replacement semantics would require a design decision.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The shared native insertion stages the chart and workbook before reopening and publishing. It obtains the relationship from the physical story part and stages identified paired text-box branches together. The replacement checks the selected occurrence, resolves the internal workbook, handles separate relationship and graph sharing, and copies or retargets the selected graph before publication. No additional atomicity, schema ordering, or opaque-preservation finding in the reviewed routes.
- Full layout scopes headers and footers by their active relationship and scopes footnotes and endnotes by physical part. The installed wheel opened genuine Word footnote, endnote, and paired text-box fixtures with chart occurrences in the expected owners and no Word chart layout diagnostic in full PDF export. This is separate from the checked measurement route in D1.
- The pinned Word receipt `native-word-f300-exact-receipt.json` (SHA-256 `8ee6c9eb0d196670343663f368bbfb4c5b991c152ccdd3b526cbd32a5c445458`) names this exact diff and records distinct editable header and updated cell series in Word. The chart placement fixtures establish native ownership. The independently hashed browser receipt `browser-receipt.json` (SHA-256 `7505520be340654731d6388a8492539a1985e8622b2d0ed1e5140c0a8e8ee100`) names this diff and records installed Chrome insertion, checked mutation and refusal, and cache/workbook equality. The reviewed Rust regression asserts the related package graphs, pairing and comment refusal. Final integrated verification remains a separate gate.
- Python and WASM retain an issuing-document or generation check before calling the native transaction. The existing direct body chart inventory keeps its selection. The package export inventory explicitly names the new owner-checked chart authoring methods and classes.
- No additional panic, structure, unrelated scope, or workspace hygiene finding. The scoped native, public binding and oracle artifacts were retained as active local sprint evidence. No source, tests, package artifacts or workflow files were changed in this pass.
