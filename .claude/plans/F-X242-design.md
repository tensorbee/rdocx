# F-X242, Form control geometry and AcroForm field model

**Status**: completed
**Sprint**: S97
**Size**: L
**Depends on**: none

## Problem

`WordLayoutResult` exposes pagination and field placements in `crates/rdocx-layout/src/lib.rs`. Existing `ContentControlRef` in `crates/rdocx/src/content_control.rs` is a body inventory, so it cannot establish rendered occurrence identity or rectangles. Legacy fields have their distinct inline field projection in `rdocx-oxml`.

## Spec reference

HLD08, The PDF backend and Word layout. HLD10, form creation and filling. HLD14, F-X242. Issue #381 body SHA-256 `f7d9cbcf79f954046b4e0f7f4bf8da3d8ba8ee85559587dcf6cf6aa966eabcd6`, comment `6200486339`. The public intake found zero open PRs.

## Approach

Add result-owned form metadata to the existing provenance layout path. `WordLayoutResult::form_fields(&self) -> &[PlacedFormField]` borrows immutable results for the lifetime of that layout. `PlacedFormField` contains `name: String`, `tooltip: Option<String>`, `value: FormValue`, `source_tag: Option<String>`, `source_control_type: Option<rdocx_oxml::content_control::SdtType>` and `occurrences: Vec<Vec<FormWidget>>`. The outer occurrence list distinguishes complete repeated story placements. Each inner list holds that occurrence's page fragments. `FormWidget { page_index: usize, rect: oxml_layout::Rect, font_id: Option<oxml_layout::FontId>, value_leaf_indices: Vec<usize> }` records one page fragment. Value leaf indices are page-local zero-based indices in the final `oxml_layout::walk` leaf traversal. They identify interactive-value and placeholder paint, with no group, unrelated content, duplicate ownership or synthetic leaf. `FormValue` has `Text { value: String, multiline: bool, date_format: Option<String> }`, `CheckBox { checked: bool }`, and `Choice { editable: bool, options: Vec<(String, String)>, selected: Option<String> }`. Option tuples are export value then display label. F-X244 classifies the signature marker from the source properties and current value.

Keep physical keys local to the layout result. For block, row and cell controls, attach ownership at the modeled physical child path as the engine traverses source paragraphs. For inline controls, follow the real `project_paragraph_runs` and `project_control_runs` order, including revision wrappers, before text segmentation. A bare paragraph ID or a string match cannot distinguish sibling inline controls. Use the field index within the source paragraph to distinguish legacy fields that share the same run position. Keep ownership through shaping, line splits and transforms until the final page placement. Derive the rectangle from actual positioned line extents and advances, including any visual placeholder used by Word layout. For a truly empty placed control, use its caret and resolved line height with one em of field width bounded by the available line region. An unplaced or geometrically unusable occurrence does not invent a widget. Format-neutral layout output and ordinary PDF serialization keep their existing interfaces.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Physical occurrences | Word body, selected header/footer, table/inline/block/cell ownership, flowing notes and positioned text | Track the same logical owner into actual painted geometry, including repeated physical instances | Layout, deterministic PDF projection, fresh layout after edit/reopen |
| Field data | `CT_SdtPr`, legacy field begin metadata and current result | Reuse qualified properties and accepted field results without reading adjacent prose or indexing by tag | Imported, filled, revised and reopened |

## Behavior contracts and evidence

| Surface | Expected behavior | Reference | Evidence |
|---|---|---|---|
| Coordinate space | Zero-based physical page, top-left origin `f64` points and actual placed extent. 1440 twips maps to 72 pt with no integral rounding. No union across a page boundary. | `WordLayoutResult` and ISO 32000-1:2008 §12.5 for downstream PDF annotations | A242-1 and A242-4 |
| Names and values | First usable tag, alias, then legacy name. Preserve case and Unicode. Ignore whitespace-only candidates. Allocate duplicates and anonymous names deterministically in source order with collision checks against all authored names. Proposed suffix `~2` and fallback `field-N`. For flat PDF root names the downstream escape must reserve the literal dot and escape marker. `showingPlcHdr` yields empty value, and authored text matching the prompt without that flag is still a value. | `CT_SdtPr`, `LegacyFormFieldDefinition`, ISO 32000-1 §12.7.3.2 | A242-2 and A242-3 |
| Types | Plain text follows its multiline flag. Rich text retains line breaks and supports multiline. Legacy text maps its current displayed result, checkbox takes checked state, list/combo keep their display/export pairs, date keeps displayed text and original format. A missing selection stays absent. | `rdocx-oxml/src/content_control.rs` and `text.rs` form definitions | A242-2 |
| Source state | Resolve control properties with qualified Word namespaces. Non-form control kinds remain layout containers or static content. A free editable combo value remains text. A uniquely matching authored choice maps to its export value. Ambiguous noneditable matches do not invent a selection. Resolve only literal legacy help as tooltip. Each render uses the chosen revision projection. | `CT_SdtPr::prepare_text_value`, `Field::legacy_form_value`, and the layout revision projection | A242-2 and A242-3 |

## Dependency readiness

No formal dependency. Verify F-X242 through an approved genuine local provider gate before F-X243 starts. Record the model source commit as an ancestor of the consumer base.

## Acceptance criteria

| ID | Input | Expected | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A242-1 | Inline plain control between adjacent prose on page 2, plus a control in a selected header | Rectangles use only the owner and correct physical pages | Word layout, F-X243 | `engine::tests::fx242_form_rects_follow_placed_owners` | qpdf geometry, A243-1 |
| A242-2 | Plain single/multiline, rich, legacy text and checkbox, modern checkbox, list, editable combo, date, legacy list | Exact type/state, current values, ordered choices and displayed date/format | Word layout, F-X243 | `engine::tests::fx242_form_values_follow_source_kind` | qpdf fields matrix |
| A242-3 | Duplicate tag, literal suffix collision, blank tag, alias, help text, placeholders and literal prompt text | Unique stable names and tooltip precedence and empty placeholder value | Word layout, F-X243 | `engine::tests::fx242_form_names_and_placeholders` | qpdf names and values |
| A242-4 | Wrapped control on one page, one occurrence split across pages 2 and 3, and the same header on two physical pages | One-page wrapping yields a bounded rectangle. The split occurrence retains both page indices for refusal. Repeated complete header occurrences remain independently positioned. | Word layout, F-X243, F-X244 | `engine::tests::fx242_form_rects_follow_placed_owners` | Native viewer repeats complete header widgets. Public fillable export identifies the split control and pages 2 and 3. |
| A242-5 | Placeholder or old checkbox/text value between adjacent static spans, including a transformed group | Only the interactive value leaves are attributed. Adjacent prose, unrelated drawings and other widget values retain their own paint identity. | Word layout, F-X243 | `engine::tests::fx242_form_value_leaves_exclude_static_paint` | F-X244 edit and clear checks |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | Same tag, separate physical owners, plus a repeated selected header | Separate identities for distinct owners and consistent identity for repeated header | Tag-only merge or page-number confusion |
| C2 | Empty / placeholder / same literal current text with a fresh edit and reopen | Only actual placeholder has empty value | Infers placeholder state from visible spelling |
| C3 | Inline and block ownership beside unrelated text with a non-zero page origin | Actual positioned geometry follows owner | Whole paragraph approximation |

## Rejected alternatives

Rescanning `Document::content_controls()` after layout loses physical owner and page information. Mutating ordinary PDF serialization cannot prove the layout geometry.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | `cargo test -p rdocx-layout --lib -- engine::tests::fx242_form_rects_follow_placed_owners --exact` and the two A242 cases in the same module | Proven missing or incorrect prior projection and correct finalized metadata. Record compile-only absence separately from a semantic RED. |
| Final | differential | F-X243 qpdf manifest and native viewer union | Actual pages, rectangles, names and values |

**Test gate**: regression.

## HLD impact

- `docs/hld/08-rendering-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

Layout, numeric coordinates, imported projections, shared consumer policy, issue acceptance and public API. Run deterministic hash, scoped case matrix, exact rectangle comparison with qpdf, workspace Clippy, applicable WASM and packaging checks. Source projection is read-only, so schema output and XML mutation stay on the existing routes.

## Hash harness

Ordinary deterministic outputs are expected to stay byte-identical on this draft route. Any identified behavior repair requiring a baseline delta must be explicitly declared and reviewed before updating the baseline.

## Implementation checklist

- [x] Trace each used owner through the paginated painter, including split, repeated and nested owners. Confirm typed property readers and supported defaults.
- [x] Add the named provider regressions and update the two HLD files. The twelve focused layout cases and the existing repeated annotation control passed. Independent microscope pass 2 cleared the reviewed source.
- [x] Integrate the local provider checkpoint at `848affd46`. The reviewed layout source and scoped evidence apply to the integrated tree. F-X243 may now claim the provider.
- [x] Pass the integrated pypdf geometry and PDF form structure, veraPDF profiles, Acrobat Reader and Preview edit and reopen, deterministic hash and golden controls, workspace Clippy, packaging and WASM checks.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |
| Q-S97-02 | F-X242 A242-4, F-X243 A243-1, F-X244 A244-1 and A244-4 | Refuse fillable PDF export when one control occurrence spans physical pages. Identify the field and the one-based physical pages. Ordinary PDF export remains available. Treat complete occurrences of repeated headers separately from one split occurrence. | Answered by the user on 2026-12-16, option B |
| Q-S97-03 | F-X242 provider representation, F-X244 A244-1, A244-2 and A244-5 | Retain the exact tag, control kind and current value for the case-sensitive `rdocx:signature:<name>` marker on an empty text control. | Answered by the user on 2026-12-16, option A |
