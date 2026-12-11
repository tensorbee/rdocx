# F-X293, Align grid-span and cell-merge empty-cell handling

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X277c
**Test gate**: regression

Preparation only at released M eb980e94c8ae1f8b42612f918482bc627e0141a0,
branch sprint/s96.1. Existing canonical planning changes are Root-owned. No
repository edits, product imports, tests, builds, native actions or network
requests were made. This draft is not formal review or implementation approval.

## Problem

Issue446 case3 reports that Table.set_cell_grid_span(0,0,2) rejects a cell whose
sole empty paragraph has right alignment, while Cell.merge consumes it and
retains one Total paragraph. This predates0.17.0. The exact authenticated issue
body is SHA256 c59b37f750d0b5309af6eef6e811641d6755cb24ef1a949f0d98a31e9c76541b.
Issue cases1/2 and the performance follow-up comment belong to F-X291/F-X292/F-X294,
not this fix. Issue446 cannot close from this case alone.

Current native cell_is_discardable_for_grid_edit at table.rs:677 requires the
entire paragraph to equal CT_P::new. It therefore treats stored justification
as content. Cell.merge_cells at :1213-1230 instead clones the one paragraph,
clears properties and root-attribute carriers for comparison only, then compares
the remaining payload to new. That is the completed F277c semantic rule, not a
hypothetical text-is-empty rule.

The grid helper also governs BOTH leading/trailing row omissions (:1875,:1893).
A global relaxation would change another operation. Native table merge and
horizontal span already have intentionally different cell-metadata/topology
admission. Reconciliation must share the content predicate without erasing
those differences or stripping source formatting as a workaround.

## Spec reference

- `docs/hld/14-development-backlog.md`, “F-X293”, exact pending story, completed F277c provider and regression gate.
- `docs/hld/03-architecture.md`:774-782, checked table content ownership and row-major merge semantics.
- `docs/hld/04-opc-and-packaging.md`:1925, preserved table/cell grid, merge and unmodelled XML state.
- `docs/hld/10-bindings-spec.md`:632-640, checked grid operations and structural invalidation, and
  :4750-4767, lone-empty merge, multiple/nontext payload and origin preservation.
- `docs/hld/12-testing-strategy.md`, “Word document-operation parity controls”, physical-owner, atomic refusal and schema/order evidence rules.
- Completed F277c plan:29 and :73 retains the exact merge predicate and content
  controls. Do not reopen its completion or reset prior review caps.

## Approach

Keep all work in existing native table.rs and existing test carriers. No new
public API, module, file, trait, generic, metadata cache or parser allowance.

1. Extract the existing substantive paragraph comparison from merge_cells into
   a private function in the SAME file, for example
   `fn lone_merge_paragraph_is_empty(paragraph: &CT_P) -> bool`.
   Its body owns the exact old comparison: clone, ignore only paragraph
   properties and CT_P::raw_is_root_attributes carriers in the temporary
   comparator, compare all remaining fields with CT_P::new. It changes no real
   paragraph and does not call text(), trim(), serialize() or a second reader.
   Actual consumers today are merge_cells and the grid-span admission branch,
   so it is not a forwarding wrapper or future-use abstraction.
2. Keep the strict row-omission result unchanged. One finite arrangement is to
   add a private concrete `allow_paragraph_properties: bool` policy argument to
   the EXISTING substantive cell_is_discardable_for_grid_edit. Both row-omission
   callers pass false. Only set_cell_grid_span_checked passes true and uses the
   shared paragraph predicate. The remaining width-only CT_TcPr and cell.raw
   checks retain the same order and fields. No generic or public flag is added.
   An equally small explicit caller arrangement is acceptable if it avoids a
   duplicated metadata list and preserves all three actual callers.
3. Adopt a finite direct ordinary-formatting domain broader than alignment alone. The operative field/source boundary is specified in the refinement below. It includes ordinary paragraph scalar formatting and qualified direct paragraph-mark properties, shading, borders and tabs. Semantic references, revision/group ownership and opaque source carriers remain outside that new grid admission. The exact report and one combined-format positive must both succeed. Do not turn this into an alignment special case or an all-imported-pPr promise.
4. Keep Cell.merge behavior byte-for-byte/semantically unchanged. Its broader
   existing pPr-only comparison, all-empty origin preservation and nonempty
   concatenation remain provider facts, not permission to drop semantic or
   opaque paragraph properties through the newly widened grid route.
5. Keep all candidate/topology checks and both binding publication policies.
   The fix changes which exact placeholder is admissible, not how owners,
   scopes, sources, widths or errors commit.

This is a source-supported bounded design direction. The operative ordinary-format field registry below closes the draft domain. Implementation still needs the smallest source-preserving substantive arrangement and actual discriminator evidence, not a new user mechanism choice.

## Consumer map

| Rule | Native/Python routes | Current provider/caller policy | Lifecycle |
|---|---|---|---|
| Grid increase | Table::set_cell_grid_span_checked, Python Table.set_cell_grid_span | Strict metadata, shared content predicate in this context only | Candidate, absorb, topology, save/reopen |
| Rectangular merge | Table::merge_cells, Python Cell.merge | Original content-preserving row-major algorithm | Both orientations, all-empty origin, returned owner |
| Leading/trailing omissions | Table::set_row_grid_omissions | Existing exact-default placeholder remains strict | Refusal before assign-back |
| Physical table selection | TableLocation::native/edit, edit_story_table | Direct, controlled/nested and related owner address | Same physical owner before/after checked edit |
| Binding publication | Conservative span or property adoption, TableGrid merge | Existing prepared revisions/scopes | Held/fresh, neighbour, first-cause staleness, failed commit |

## Behavior contracts and evidence

Existing public signatures remain unchanged:

- Rust `Table::set_cell_grid_span_checked(&mut self, row_index: usize,
  cell_index: usize, span: Option<u32>) -> Result<()>`, table.rs:1918.
- Rust `Table::merge_cells(&mut self, from: (usize,usize), to: (usize,usize))
  -> Result<(usize,usize)>`, table.rs:1150.
- Python `Table.set_cell_grid_span(self, row: int, col: int, span: int | None)
  -> None`, stub:1979, binding table.rs:1137.
- Python `Cell.merge(self, other: Cell) -> Cell`, stub:2089, binding:2309.

Grid None/1 removes span, zero refuses. Python row/col normalize possibly
negative physical indices through cell_coordinates (:637) before the native
operation. Existing PyO3 span conversion remains unchanged. Native error order
is zero, active grid, row/ranges/cell, desired boundary, checked width, each
consumed cell, existing-span coverage, final topology. Preserve the exact
nonempty error and overflow/cut-span errors. Do not move classification ahead
of source/topology/bounds checks or mask an error with a retry.

Retain the consumed cell's width-only tcPr guard: no grid_span/h_merge/v_merge,
borders, shading, v_align, no_wrap, margins, text_direction, cnf_style or raw
metadata. Origin tcPr remains its own source, width becomes checked sum of
covered grid widths and gridSpan is present only above1. No style/model fields
are erased from the surviving paragraph. Bare paragraph root-attribute carriers
are ignored only in the already approved semantic placeholder comparison.

Exactly one paragraph must remain on the required Total case. Runs, even an
empty styled run, hyperlinks, fields, tabs/breaks, whitespace text, drawings,
notes, comments, bookmarks, revisions, equations, controls, ruby, unknown raw
children, nested tables and multiple empty paragraphs are NOT a newly empty
cell. Grid span refuses to discard them. Cell.merge retains substantive
content according to its existing rule, so parity means common semantic
classification, not that both APIs discard arbitrary content.

The canonical repro uses literal "Total". Include a distinct " Total" companion
to prove leading whitespace is not trimmed, and a consumed whitespace-only
paragraph negative to reject text().trim().is_empty() implementations.

No new drawing/marker/Field owner deletion policy is introduced. Preserve
source neighbour bytes and unknown XML, preserve target paragraph formatting,
and preserve merge membership/width/order. No new unit rounding or baseline.

## Dependency readiness

F277c is actually done in closed S96, not a pending design provider. F293 can
prepare against current M without resetting it. Root owns canonical planning
and later implementation leases. F291/F292 remain independent issue446 owners,
sharing document/source carriers only through normal integration. No child
completion here closes the whole issue or changes sprint delivery counts.

## Acceptance criteria

| ID | Setup | Observation | Local carrier / final evidence |
|---|---|---|---|
| A1 | Exact1x3 Table Grid, Total then empty RIGHT paragraph | Span2 succeeds, one Total paragraph survives, two physical cells, correct width/span | Actual released/source predecessor RED then native/installed GREEN |
| A2 | Same bytes through Cell.merge | Existing merge output and origin formatting unchanged | Paired real Native/Python semantic comparison, saved XML |
| A3 | Leading Total space, empty aligned cell, untouched third cell | Exact text including space, no whitespace insertion/trimming, neighbour retained | Different invariant in existing native/binding carriers |
| A4 | Text/nontext/opaque/semantic-property negatives | Grid refuses without publication or bytes/owner changes, merge retains its original behavior | Positive/refusal pairs and original errors |
| A5 | Direct versus nested/control/related physical tables | Correct table edited, unrelated same-shaped table unchanged | Existing physical-source provider, held/fresh/reopen |
| A6 | Structural vs no-op/property | Existing scope invalidation once when count changes, no fabricated new rule for unchanged count | Prepared publication and stale first-cause tests |
| A7 | Leading/trailing omissions | Previously refused formatted cells still refuse | Both actual shared-helper callers pinned |
| A8 | Imported/root/cell metadata and COW | New positive source retained until intended consumption, opaque negative exact bytes, clone untouched | Serialized package/member comparison and final affected SDK |

## Test matrix

| Case | Combination | Wrong implementation rejected |
|---|---|---|
| Exact report | RIGHT sole empty, Total target | Old CT_P exact-default predicate |
| Different invariant | " Total" and whitespace-only consumed neighbour | Text trimming and broad visible-text emptiness |
| Multiple empty paragraphs | Two paragraphs/no text | Dropping any text-empty cell |
| Each nontext family | Bookmark/comment/note/field/revision/drawing/raw/controls | Accepted-view text loss or source-owner loss |
| pPr boundaries | alignment and combined ordinary formatting positive vs numPr/sectPr/pPrChange/opaque pPr negative | Treating all properties as safely discardable in NEW grid domain |
| tcPr only | Width positive vs shading/border/cnfStyle/raw negative | Reusing Cell.merge's looser cell-format admission |
| Strict omissions | Leading and trailing pPr-only edge | Accidental third-consumer behavior expansion |
| Native/body vs nested/control | Same row/col shapes, different physical owners | Direct ordinal used as a universal owner address |
| Lifecycle | Warm clone, held cells, refused attempt, fresh+reopen | Candidate leaks, stale owner reuse or broad revision bump |

## COW publication and refusal detail

Native Table method clones CT_Tbl and assigns back only after successful
validate_table_topology (:2004). Its failure must leave the model unchanged.
Do not invent an extra internal-cache-preservation promise for a prior public
Document::table_mut acquisition: document.rs:39279 already invalidates layout
before returning its mutable view. Preserve that existing contract.

For public binding refusal, the original Document remains separate from
clone_for_staging. TableLocation selects and edits the candidate, then
set_cell_grid_span chooses Conservative preparation when cell count changes,
otherwise adopt_property_edit (:1157-1168). No publish on operation/preparation
failure. Cell.merge checks cross-document first, each owner, actual same-table
location, same-cell no-op, then stages native merge, prepares TableGrid, captures
returned owner and commits (:2315-2381). Keep both policies, not a common broad
Conservative replacement that invalidates unrelated siblings.

For transaction-style Native checks use existing edit_story_table
(document.rs:36118) around the checked operation when the test promises whole
Document publication semantics. No new facade entry point is required.

## Rejected alternatives

Catching the nonempty error, deleting pPr before calling, serializer/text-only
emptiness, duplicate classifiers, global helper relaxation, changing unchecked
Cell.set_grid_span, broad formatting loss and re-creating owners after failure
are rejected. No unrelated row/column insertion or split behavior changes.

## Test plan

Gate: **regression**. Use existing table.rs tests
issue432_merge_drops_only_a_lone_empty_paragraph (:3625) and
issue432_merge_keeps_nontext_owners_and_multiple_empty_paragraphs (:3724).
Add decisive shared-predicate/grid positives and negatives in that module.
Use integration_test.rs checked_row_cell_topology_is_atomic (:8836) for actual
public native setter bounds/width/shrink/COW/refusal, and existing physical
source table carriers rather than another integration binary.

Installed Python positive/refusal/lifetime belongs in existing test_core.py
near test_issue432_merge_removes_only_empty_cell_paragraphs (:16705), with the
actual public setter, alignment enum, fresh table lookup after structural edit,
held/fresh owners, exact saved XML and reopen. Preserve current
 test_fx211d_merge_opaque_refusal_preserves_package_and_owners (:8810) and
 test_formatting_tables.py::test_cells_merge_through_the_checked_table_operations
(:523) unchanged in meaning. A helper-only GREEN is insufficient.

Retain one actual old artifact/source RED after successful semantic setup and
the exact nonempty exception, then GREEN from a freshly authenticated installed
successor. No tests have run in this preparation. Batch unique local regressions
and scoped checks, then independent review. Final affected schema-order/SDK,
installed3.9/3.12/typing and hash/risk riders join the integrated union once.
No new mandatory native Word campaign follows from this regression-only story.

## HLD impact

- docs/hld/03-architecture.md, shared semantic predicate and narrower grid metadata boundary.
- docs/hld/04-opc-and-packaging.md, only precise preserved cell/paragraph payload and emitted child order.
- docs/hld/10-bindings-spec.md, actual setter/merge admission and unchanged invalidation policies.
- docs/hld/12-testing-strategy.md, different invariant and same-source physical/refusal controls.

This is the exact semantic work list for the selected finite domain. Keep historical F277c completed plan
and public signatures intact. The finite direct-format domain does not claim every imported property representation is qualified.

## Risk routing

Compatibility/order: shared classification and row-major preserved merge.
Cached projections: count-changing publication, held/fresh and same-owner facts.
Multiple physical contexts: actual direct/nested/controlled/related table owners.
Shared consumers: Native and Python setters versus Cell.merge and strict omissions.
Parser/serializer: preservation-only import and generated schema child order,
unknown raw bytes and property-revision controls. No parser implementation
change is selected. Public binding: installed signature/type/error/refusal
agreement, no API addition. Contributed criterion: pin exact body/case and no
case1/2 waiver. Source/resource/private Field checks remain mandatory.

## Hash harness

Expected unchanged49 hashes/seven deterministic pixels. The required output
change is a newly successful previously refused operation, not alteration of
existing sample semantics. Stop and explain any sample delta before adoption.

## Implementation checklist

- [x] Close exact additional pPr admission domain and all three helper callers.
- [x] Preserve completed Cell.merge behavior and strict row omissions.
- [x] Record actual public setter predecessor RED and authenticated successor GREEN.
- [x] Prove opaque/semantic payload refusal, physical ownership and COW publication.
- [x] Update all four listed HLD files before the actual clean independent implementation review.
- [ ] Execute final affected schema/order, complete installed runtime/typing, hash/pixel and inherited integrated risk union before final acceptance.

## Open questions

F293-F1 is answered technically in the refinement below. The new grid route admits the enumerated direct ordinary formatting domain, not only jc. It preserves strict row omissions, current broader Cell.merge semantics and refusal for unproved semantic/source-capsule states. No new product, numeric or error policy question is introduced. The implementation must use the smallest substantive shared classifier and metadata admission arrangement, with no parser framework, new file or per-field test expansion. Broader imported-format qualification would need actual source proof and is not silently supplied by the field inventory.

## Intake and authority

Issue446 https://github.com/tensorbee/rdocx/issues/446, authenticated created
2026-11-09T11:48:29Z and updated11:54:13Z. Full body hash appears above and in
.claude/scratch/S96.1-design-inputs/f-x293/INPUT_PINS.json. The one current comment extends case1 performance, not case3.
Fresh intake records no open PR. User exclusions264/281/377 and parked381 remain
unchanged. Scope registration is not implementation, qualification or closure.

## Canonical adoption and current scope

Adopted by Codex as a draft on2026-11-09 under the user's all-open-issue direction. All eleven active designs require contract closure and approval before implementation. F-X284 opening review remains first. No claim, successful reproduction, build, timing/native observation or completion is recorded. Scope includes Issues424/430/437/445/446 and every open PR if one appears on refresh. Issues264/281/377 remain excluded,381 stays in S97, and the earlier Q-S961-01/Q-S961-02 are answered by the user, without approving unproved implementation. Issue446 closure requires F-X291/F-X292/F-X293/F-X294 actual acceptance.

## Operative ordinary property domain, draft refinement

Adopted by Codex on2026-11-09 as a source-supported draft boundary, not implementation or approval. This supersedes only the earlier alignment-only proposal. The complete field registry and source pins are at `.claude/scratch/S96.1-design-inputs/f-x293/property-domain`. All real source/metadata, COW and first-error discriminators remain due.

# F293 ordinary property-domain refinement

Read-only source-supported preparation. Supersedes only the jc-only domain
proposal in the earlier temporary draft, not its frozen files or a canonical
plan. No source/tests/runtime/UI/network actions, no approval or formal review.

## Proposed finite ordinary formatting domain

Admit all currently enumerated ordinary scalar paragraph formatting below,
plus explicitly qualified nested borders, tabs, shading and direct paragraph
mark RPr. This covers alignment, spacing/indents, keep/widow/page-break policy,
line breaking, direction and direct paragraph-mark font formatting. It is not
an alignment special case, visible-text heuristic or an all-pPr promise.

All57 current CT_PPr fields and59 current CT_RPr fields are inventoried with
source/type/domain in `.claude/scratch/S96.1-design-inputs/f-x293/property-domain/FIELD_REGISTRY.json`. Counts are checked against actual
source declarations, not historical prose. The registry is the exact field
list, and the prototype must be updated deliberately for a future field.

### Paragraph scalar whitelist

jc, space_before, space_after, line_spacing, line_rule, before_autospacing,
after_autospacing, ind_left, ind_right, ind_start, ind_end, ind_first_line,
ind_hanging, keep_next, keep_lines, page_break_before, widow_control,
suppress_auto_hyphens, kinsoku, word_wrap, overflow_punct, top_line_punct,
auto_space_de, auto_space_dn, snap_to_grid, bidi, suppress_line_numbers,
adjust_right_ind, contextual_spacing, mirror_indents, suppress_overlap,
text_direction, text_alignment, textbox_tight_wrap.

These are direct value formatting in CT_PPr at paragraph_properties.rs:312-387.
The existing public setters in rdocx/src/paragraph.rs:1351-1665 and :2046-2519
supply real consumers. Width, layout, line heights or empty-page effects of the
formatting do not turn it into inline content. The operation deliberately
consumes a content-empty formatted placeholder, just as the existing merge
contract permits. Do not strip these values from the source to bypass a guard.

### Restricted paragraph states

Leave these at their exact current default in the allowed prototype:

- style_id, cnf_style and outline_lvl. A reference can indirectly select
  numbering/outline semantics, and outline is itself navigation state. The
  standalone native Table classifier has no complete style/numbering provider
  proving a particular reference harmless. They are an explicit unproved domain,
  not newly classified plain formatting or a reason to scan the whole document.
- frame, sect_pr and div_id. They carry positioned or section/group ownership.
- num_id, num_ilvl and every raw numPr attribute/child/value carrier.
- numbering_revision and its XML/position fields, change, revision_xml and
  revision_xml_positions. They can retain property revisions or opaque content.

Use the exact FIELD_REGISTRY names. Unknown or newly added fields do not become
allowed by clearing the whole properties object.

### Direct paragraph-mark RPr whitelist

The real mark-font owner is ParagraphMarkFont in paragraph.rs:698-864. It has
actual bold/italic/underline/strike/size/family/colour setters. The finite RPr
prototype may copy all these current ordinary fields, preserving values:

font_ascii, font_hansi, font_east_asia, font_cs, font_ascii_theme,
font_hansi_theme, font_east_asia_theme, font_cs_theme, font_hint, bold, bold_cs,
italic, italic_cs, underline, strike, dstrike, sz, sz_cs, color, color_theme,
color_theme_tint, color_theme_shade, highlight, caps, small_caps, vert_align,
spacing, width_scale, position, vanish, outline, shadow, emboss, imprint,
no_proof, snap_to_grid, web_hidden, kern, effect, complex_script, emphasis_mark,
rtl, language, language_east_asia, language_bidi. Shading and border use the
nested rules below.

Require style_id absent, font/color/language extra-attribute vectors empty,
fit_text absent, east_asian_layout absent, spec_vanish absent, office_math
absent, all revision_markers/change/revision_xml/position carriers default.
FitText and EastAsianLayout have actual grouping IDs at run_properties.rs:228-255.
Spec-vanish/OfficeMath and indirect character-style semantics are not proved
safe merely because the paragraph has no text. These are intentionally outside
this finite new grid domain, with unchanged refusal rather than silent deletion.

## Nested ordinary values and source carriers

Never copy a whole nested object blindly. Reconstruct only its named fields
and compare to the original, with explicit source checks where equality omits
provenance. Preserve Option Some(empty) versus None in the comparator so a
legitimate explicitly empty formatting element can qualify without normalization.

| Nested value | Copied current ordinary fields | Required boundary |
|---|---|---|
| CT_Shd | val, color, fill, theme_color/tint/shade, theme_fill/tint/shade | extra_attributes empty, reconstruct all current fields |
| CT_BorderEdge | val, sz, space, color | extra_attributes empty AND source_xml None |
| CT_PBdr | top,bottom,left,right,between,bar | Every present edge passes preceding rule |
| CT_TabStop | val,pos,leader | source_occurrence None, checked explicitly |
| CT_Tabs | tabs in exact original order | Every stop passes preceding rule |
| CT_RPr border/shading | Same qualified child values | No retained field/group/raw authority |

A border's source_xml can contain opaque children, and extra_attributes can
hold foreign/producer or unmodelled Word values (borders.rs:21-42). Those are
not safely erased by a semantic-looking typed edge. CT_Shd extras likewise
retain unsupported source values, properties.rs:21-48. Conservative refusal is
required until a specific source-carrier proof is added to the design.

Critically, CT_PPr.revision_xml is NOT solely revision markup. The parser
captures even ordinary border and tabs containers into modeled source capsules
at paragraph_properties.rs:788-817 and :903-915. tab_source (:1323) recovers the
actual capsule, while refresh_tabs_source (:1330) merges its physical occurrence.
Therefore the domain above accepts direct typed/authored ordinary formatting,
but does not claim every imported border/tab representation qualifies. A nonempty
source capsule remains refused, even if its typed projection looks ordinary.
No parser or roundtrip is run to manufacture source authority for this check.

CT_TabStop PartialEq deliberately ignores source_occurrence (borders.rs:615-619,
regression:1032-1064). Native TabStopRef::checked_values uses the source occurrence
at paragraph.rs:655 to recover actual token semantics. A prototype equality
ALONE would accidentally admit an excluded source carrier. Explicitly require
source_occurrence None before comparing/constructing the typed stop. This same
rule rejects a dangling ordinal even if no raw tabs capsule accompanies it.

These imported capsule, style/reference and grouping cases are the exact
unproved states. They are not alignment-only exceptions, not proof that opaque
source is empty, and not a proposed future API. A broader imported-format-only
proof could be designed later, but may not be smuggled into this patch.

## Concrete prototype algorithm

All code stays inside existing native table.rs. First run a private substantive
ordinary-property admission guard, then the shared historical lone-placeholder
content predicate. Do not modify that shared predicate's meaning or the real
cell/paragraph.

1. Absent pPr passes this metadata guard. For Some(pPr), exhaustively destructure
   EVERY current CT_PPr field with no `..` pattern. Reconstruct an allowed
   CT_PPr::default-based prototype by explicitly copying only the scalar list
   above and qualified nested options. All other fields stay at current defaults.
   Compare original properties to the allowed prototype. A new field must break
   the exhaustive destructure at compile time, not silently join the whitelist.
2. For Some(mark RPr), perform the same exhaustive-field and finite-prototype
   operation with the complete RPr list in FIELD_REGISTRY. Preserve original
   typed values, never effective-style interpretation or text projection.
3. For nested types, use exhaustive destructures/current explicit constructors
   and the source predicates above. Do not use struct update with the ORIGINAL
   value or clone an opaque container. Future nested fields likewise require
   classification. Tab source_occurrence is checked directly despite its Eq.
4. After metadata admission, the shared content predicate still requires exactly
   one paragraph whose remainder after ignoring properties and recognized root
   attribute records equals CT_P::new. Every run, hyperlink, field, comment,
   bookmark, revision, note reference, drawing, equation, control, ruby and raw
   body child remains nonempty. No trimming, actual reader or serialization.
5. Keep unchanged cell metadata admission and candidate/topology publication.
   The original grid tcPr width-only test and cell.extra_xml check still apply.
   Both row-omission callers keep exact-default strictness. Cell.merge still
   executes its historical broader property-ignoring predicate, including
   all-empty origin formatting retention. No completed-provider change.

A suggested substantive private function name is
`grid_span_paragraph_properties_are_ordinary(&CT_P) -> bool` or the narrower
`ordinary_grid_placeholder_properties(&CT_PPr) -> bool`. It performs these
actual checks, not forwarding. Choose one local arrangement avoiding duplicate
lists, new public arguments or a provider graph. No new trait/generic/file.

## Minimum discrimination, no expanded campaign

Beside the exact right-alignment repro, use ONE combined ordinary formatting
positive with spacing/indent/keep/direction and a direct mark font. It must
succeed through both public setters, preserve exact Total/leading-space target
and leave one target paragraph. This rejects a jc-only special case. Optional
separate authored shading/border/tabs can join the same existing native carrier
where those nested branches are actually implemented.

Use existing semantic/nontext/opaque/refusal controls, with only the needed
property-negative examples: numbering or pPrChange, opaque child/source capsule,
and indirect style reference. They must refuse grid consumption and preserve
source/owner state. Existing merge behavior and both strict row omissions stay
unchanged. Do not add a Cartesian property matrix, new integration binary,
whole-suite/oracle run per worker or native parity claim. The original draft's
COW/publication/error-order/physical-table and final schema checks still apply.

## Readiness conclusion

This closes a broad finite direct ordinary-format domain rather than jc-only.
The exact unproved imported/reference/grouping states are named and remain
outside the new acceptance. Root can adopt this finite domain in the canonical
F293 plan, retaining the explicit limitations. No user mechanism decision or
approval is inferred. Extending to all imported pPr representations would need
additional source proof and is not claimed by this amendment.

## Initial contract approval, 2026-11-09

Codex completed the canonical semantic contract closure and approved the concrete source repair and its exact local/final obligations. Both user scope decisions are preserved. Existing callable consumers, imported states, payload/owner/lifetime boundaries, acceptance criteria, local/final evidence, actual dependency status, risk routing and definitive initial HLD impact were reconciled against released M. Historical preparation wording describes its earlier stage and does not override this approval. Approval supplies no execution, actual provider completion or final acceptance. Any production repair outside the precise approved scope requires a revised closed and reviewed contract before product edits. The actual opening F-X284 checkpoint still precedes product implementation.

## Local implementation checkpoint, 2026-11-09

This section records the later actual execution stage. Earlier preparation-only, draft, unclaimed and unperformed statements describe their historical stage. Status remains approved and F293 remains in-progress, without provider or delivery completion. The canonical F293 plan and workflow commands were unchanged at current11f94112 before this worker-local checkpoint. Unrelated F288 plan/review changes are not overwritten.

The actual claim Base is `c6e71aa89c43155460444fc3e93cefebfb91461c`. The six reviewed source/test/HLD identities are frozen in `/private/tmp/rdocx-s961-f293-implementation-1/FINAL_BOUNDARY.json`. Actual independent `.claude/reviews/F-X293-grid-microscope-pass-1.md` reports0defects,0smells,0nits, SHA256 `87aaa5277f028e3bf655dbaa961dfe7a621a3f8d5766b4bffbcf85c3335ee1b9`. No reviewed product/test/HLD file changed after that freeze. All57/59 fields and the nested registry match, both strict omission callers and the historical broader merge remain distinct.

Genuine Native2RED and installed Python2RED follow successful same-byte merge/reopen and zero-run/property setup before the exact old span refusal. Earlier fixture compile and missing-dependency failures remain separate. Fixed source has9unique Native passes,1existing public topology integration pass, affected Native/binding check0 and strict NativeClippy0. The initial prototype compile101 remains retained. Actual format-check0, HLDprose0, adapters0 and diff0 apply to unchanged source.

The ordinary releasewheel producer/install/import and complete RECORD/payload admission pass. Wheel SHA256 `0dfc607f16da35fb8510f534f397e1ee347be382dbfb3fbb519a0b9ccd608a6e`, installed native `abb642fe21b19743e0033869e716837315ac9003bb97e8bb30152464eeed4a4a`. No private overlay, stale predecessor successor credit, CLI or elapsed/native-Word claim is used.

Installed local evidence is19unchanged passing cases plus2corrected passing cases under the same fixed artifact. The original21-case command remains failed19/2. Both successful setters originally failed an extra blanket raw XML equality against merge. Actual capture proves only four redundant table-root namespace declarations, equal to root bindings, differ. Root approved the precise test-only lexical comparison, exact other-member bytes, expanded-tree and original clone/reopen suffix. Only that parametrized function changed and only its2cases reran. All source/opaque refusal, partial/same-count, nested/footer/control and existing merge/scope cases retain their actual outcomes.

Actual old-artifact merge-only opens of both exact captured inputs preserve the original merge/getter/save/reopen/save history. Both complete ZIP and member bytes equal current merge outputs. No declaration difference is waived or attributed to a product repair. Public physical edit and Conservative/property/TableGrid publication policies remain unchanged.

Feature-bound `/verify --scoped F-X293` consumes these applicable actual observations and the real clean review. Current metadata prose checks explicitly include this plan and the untracked review. Evidence and current checks are in `.claude/scratch/F-X293-scoped-verification.json`. Preparation uses only `sprint-final-acceptance`.

Final affected schema/order SDK, complete installed3.9/3.12 and typing,49hashes/seven deterministic pixels, WASM/docs/archive/hosted and inherited risk applicability remain pending at `/verify --full` and `/sprint-review S96.1`. This story creates no new mandatory Word UI campaign. No performance/RSS/source-budget, broad imported-property, status/capacity, provider or Issue446closure claim follows. Issue446 still requires the full F291/F292/F293/F294 union.
