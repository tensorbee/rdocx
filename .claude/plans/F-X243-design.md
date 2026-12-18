# F-X243, Field appearance streams, full-font resources and conformance

**Status**: completed
**Sprint**: S97
**Size**: L
**Depends on**: F-X242

## Problem

`crates/oxml-pdf/src/lib.rs` prepares page fonts and routes to `writer::write_pdf_impl`. `PdfOptions` currently selects an archival profile. `crates/oxml-pdf/src/writer.rs` and `structure.rs` have link annotations and tagged structure, with no AcroForm publisher.

## Spec reference

HLD08, The PDF backend. HLD12, conformance evidence. HLD14, F-X243. Issue #381 pin in F-X242. [ISO 32000-1:2008](https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf), §§12.5.5, 12.5.6.19, 12.7 and 14.7 to 14.8. [veraPDF CLI validation](https://docs.verapdf.org/cli/validation/).

## Approach

Add `oxml_pdf::render_to_pdf_with_form_fields(layout: &LayoutResult, fields: &[PdfFormField], profile: Option<PdfConformance>) -> Result<Vec<u8>, PdfError>`. `PdfFormField` contains `name: String`, `tooltip: Option<String>`, `value: PdfFormValue` and `occurrences: Vec<Vec<PdfFormWidget>>`. `PdfFormWidget` takes the same `page_index`, `rect`, `font_id` and `value_leaf_indices` types as the F-X242 fragment. `PdfFormValue` has the three payloads specified in F-X242 without Word types. F-X244 adds `Signature` with no value. The Word facade translates the provider result and gives the lower writer the actual occurrence boundaries. Validate the entire option before writing bytes. An empty field slice uses the existing ordinary or archival route.

Reuse the page writer and its indirect-object allocator. Add a root AcroForm entry, a field tree, and page annotations that point to actual widget objects. Use a separately embedded full static TrueType font with editable or installable embedding permission, deterministic widths and an encoding that addresses the documented character coverage when viewers edit text. Give every appearance its own local font resource and keep the field `/DR` and `/DA` in sync. Encode `/V` and `/Opt` as PDF text strings independently of the character codes used in appearance streams. Preserve authored date formats in a passive catalog XMP extension mapping PDF field names to exact Word format strings. Omit entries on absent formats and add the matching PDF/A XMP extension schema alongside existing declarations. Allocate widget keys in the existing tagged structure writer after current page parent keys. Preserve ordinary output allocation order when the option is off.

When the option is on, the widget appearance owns the interactive value. Suppress the validated page value leaves on that route so editing or clearing a widget does not expose stale flattened text, placeholders or checkbox glyphs underneath. Preserve unrelated paint, source order and structure. Existing page-drawing and structure walks must agree on the leaves actually emitted. Keep valid group transforms, clips and marked-content references after selective suppression.

`PdfFormWidget` also accepts `reading_order_anchor: Option<(usize, bool)>`. The tuple is a page-local original paint leaf index and an after-leaf flag. The field adapter supplies the actual layout caret anchor when the widget has no value paint. The writer resolves it against the original traversal and containing marked owner before filtering leaves, then carries the resulting insertion boundary into the filtered traversal. Positions tied at a boundary retain stable field order. A supplied out-of-page anchor or an anchor together with owned value leaves is invalid. A tagged page that already emits marked content requires an anchor for an empty widget. With no marked content on the page, include the unanchored widget directly in page order. An untagged page does not require an anchor. The reasons for the explicit anchor are recorded in microscope D1.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Widgets | Catalog `/AcroForm`, page `/Annots`, parent fields and widget `/P` | The page and field trees share the same indirect widget object | Plain, tagged, archival, qpdf and viewers |
| Appearances | Full field font in `/DR` and matching `/DA`, individual `/AP` streams | Field resources and visible page subset have distinct lifetimes | Initial render, typed text, save and reopen |
| Tagging | Existing structure tree, `/Form`, `/OBJR` and annotation `/StructParent` | Preserve annotation and MCID parent lookup without key collisions | PDF/UA validator plus human check |

## Behavior contracts and evidence

| Surface | Expected behavior | Reference | Evidence |
|---|---|---|---|
| Placement | Convert `[x,y,w,h]` with page height H to `[x,H-y-h,x+w,H-y]`. Example H=792, x=72, y=100, w=80, h=20 gives `[72,672,152,692]`. Validate finite geometry and page references before writing. No page-one fallback. | ISO 32000-1 §§8.3, 12.5 | A243-1 |
| Field dictionary | Text/checkbox/choice mappings, applicable multiline and combo/edit flags, Unicode text strings, ordered options and distinguish present empty from absent choice. Checkboxes use compatible `/V`, `/AS`, `/AP /N` on and `/Off` names. `/AP` exists on every widget, and `/NeedAppearances` is absent. Export dates as ordinary editable text with the current displayed value and retained authored format metadata. Preserve absence when the source omits the format. Use no field action for validation or reformatting. | ISO 32000-1 §§12.5.5 and 12.7.4 and existing conformance preflight | A243-1, A243-2, Q-S97-04 |
| Licensing and coverage | Use an embeddable full field font with documented character coverage. Prefer the source face when qualified. Preflight existing displayed values and choice labels against the selected field font and refuse an unrepresentable value before writing bytes. Test a typed character absent from initial paint but inside the documented coverage. | Existing font preparation, font license and embedding bits, ISO 32000-1 §§9 and 12.7.3.3 | A243-3, Q-S97-05 |
| Tagged output | One reachable `/Form` structure element per widget with one object-reference child and correct parent-tree linkage. Use structure tab order for pages with widgets. Preserve existing marked content and links. Use the authored tooltip for `/TU` if present. If no usable tooltip exists, put the stable field name in the Form element's `/Alt` and leave the authored tooltip absent. Place the Form association in position among the existing page content so reading and tab order correspond to layout. | ISO 32000-1 §§14.7 to 14.8 and [PDF/UA-1 rules 7.18.1 and 7.18.4](https://github.com/veraPDF/veraPDF-validation-profiles/wiki/PDFUA-Part-1-rules) | A243-4 |

## Dependency readiness

F-X242 completed its local provider checkpoint at `94769f601` before F-X243 claimed `027453971`. Under Q-S97-06, independent microscope pass 5 and the five passing provider cases on integrated source `2f1322a5b` supply the local dependency gate for F-X244. Final pypdf, veraPDF and viewer evidence remains due.

## Acceptance criteria

| ID | Input | Expected | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A243-1 | All field kinds, two page sizes, two physical pages, existing link, and an attempted field split | Exact field/page graph, types, values, flags and rectangles on admitted input. Refuse a split control occurrence before emitting bytes. | Writer, pypdf, F-X244 | `writer::tests::fx243_form_widgets_bind_fields_and_pages` | pypdf field and page inventory and public split refusal |
| A243-2 | Empty text, checked and unchecked widgets, selected/unselected and editable choice, dates with and without authored formats, and existing neighbor text beside an interactive value | Every widget has `/AP`, correct checkbox states and no `/NeedAppearances`. Date fields retain the displayed value and exact authored format or its absence. The interactive value appears through its widget and surrounding static paint remains on the page. | PDF and viewers | `writer::tests::fx243_form_appearances_match_values` | A244-5 and the approved date behavior |
| A243-3 | Type a supported character absent from all initial page subsets, and export a separate fixture with existing text outside the qualified coverage | Appearance resources include a usable full compatible font and edited content reopens. The unsupported existing text causes a field-specific preflight error. | Writer, Acrobat Reader and Preview | Appearance case inspects full font data and checks refusal before output | Native fill, save and reopen |
| A243-4 | Tagged form with one authored tooltip and one field without a tooltip, an empty inline widget between two same-line marked leaves, and an existing-link companion control | Valid `/Form` links, before/Form/after order for the empty widget, structure tab order, fallback accessible name and preservation of the companion link. The complete form passes PDF/A-2b, PDF/A-3b and PDF/UA-1 on content that qualified before adding widgets. | Writer, validators | `writer::tests::fx243_form_structure_owns_widget_references` and empty inline anchor case | veraPDF 1.30.2 `-f 2b`, `-f 3b`, `-f ua1` on exact qualifying form artifacts |
| A243-5 | Empty field slice with default and archival profiles | Ordinary bytes equal the pre-feature bytes | Native writer and all off routes | Existing `ordinary_pdf_api_remains_byte_identical` and new writer cases | Hash and golden gate |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | Existing link and two widgets on one page, another widget on page two | Annotation IDs resolve through independent parent structures | Lost links, dangling widget, parent key collision |
| C2 | Checked and unchecked with non-ASCII text outside page subset | Native save shows changed values and correct appearances | Page font reused as an inadequate field font |
| C3 | Invalid geometry/font beside a valid field and a zero-field document | Whole export fails before publication for invalid form, identical bytes for empty form | Partial document or incidental catalog churn |

## Rejected alternatives

Viewer-generated appearances cannot satisfy PDF/A requirements. Bitwise PDF snapshots alone do not test annotation ownership, typed glyph coverage or native editing.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | `cargo test -p oxml-pdf --lib -- writer::tests::fx243_` | Approved local provider gate. Require all three named widget, appearance and structure cases to pass against the integrated provider. |
| Final | differential | pypdf 7.2.0 AcroForm and page-annotation inspection, veraPDF 1.30.2 profiles `2b`, `3b`, `ua1`, and A244-5 native matrix | Use the pinned tools and hashes in `/private/tmp/rdocx-s97-pdf-oracles.cgGDsb/PROVENANCE.md`. pypdf is the explicit Issue #381 alternative to qpdf. Retain each input and output digest with its result. |

**Test gate**: differential.

## HLD impact

- `docs/hld/08-rendering-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

Serializer, font embedding and licensing, public API, cross-crate source transfer, external oracles and shared defaults. Run structure and font discriminators, pypdf, veraPDF and viewers, deterministic hash and pixel, WASM, workspace Clippy and packaging/archive checks.

## Hash harness

Ordinary deterministic outputs are expected to stay byte-identical on this draft route. Any identified behavior repair requiring a baseline delta must be explicitly declared and reviewed before updating the baseline.

## Implementation checklist

- [x] Close repertoire, dates and split policy. Verify actual font embedding license and representation. Close A243-1 through A243-5 discriminator contracts, and approve an actual LOCAL provider gate if F-X244 will start before final differential acceptance.

- [x] Integrate the approved local provider checkpoint at `2f1322a5b`. The five writer cases passed, including the three cases named in Q-S97-06.
- [x] Pass final pypdf and veraPDF inspection, Reader and Preview editing and reopen, deterministic hash and pixel checks, WASM, workspace Clippy and packaging.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |
| Q-S97-02 | F-X242 A242-4, F-X243 A243-1, F-X244 A244-1 and A244-4 | Apply the split-control refusal approved in F-X242. The layout-to-PDF handoff must preserve occurrence boundaries and physical page indices so the writer can distinguish a split from repeated complete widgets. | Answered by the user on 2026-12-16, option B |
| Q-S97-04 | F-X243 A243-2 and A243-4 | Use ordinary editable text with the current displayed date and the authored format retained as metadata. Avoid viewer enforcement and keep PDF/A qualification mandatory. | Answered by the user on 2026-12-16, option A |
| Q-S97-05 | F-X243 A243-3, F-X244 A244-4 and A244-5 | Guarantee the documented coverage of each qualified licensed embedded field font. Fail fillable export with a field-specific error if the font cannot represent existing field text. | Answered by the user on 2026-12-16, option A |
| Q-S97-06 | F-X243 A243-1 to A243-5, F-X244 A244-1 to A244-5 | Start F-X244 after the integrated writer passes the three named widget, appearance and structure cases and clears independent review. qpdf, veraPDF, Acrobat Reader and Preview remain final acceptance gates. | Answered by the user on 2026-12-16, option A |
