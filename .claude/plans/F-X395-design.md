# F-X395, Preserve hyperlinks in imported simple field results

**Status**: approved
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X337, F-X349
**Test gate**: regression

Revision2 addresses independent contract pass1 D1 under Q-S961-INT-358. Draft1 is preserved at `.claude/scratch/F-X395-design-20261120/F-X395-design-draft1.md`, SHA-256 `1a62b7881d3b1a5083c68f31ff1a0b0b2028e7b8ce7f8e836ddb97cc1de8be68`. The nonzero review remains unchanged. This revision was authored as normal design. INT approves the resulting contract after independent pass2 reports0defects,0smells,0nitpicks. Implementation and qualification remain pending.

## Problem

An imported simple field can retain an ordered result owner with the correct hyperlink and still export only its label. `CT_P::accepted_view_projection` reparses an unchanged simple field, appends `view.runs` and assigns every appended run the enclosing paragraph's hyperlink index. It discards `view.hyperlinks`. The direct loss is at `crates/rdocx-oxml/src/text.rs:18650-18651`. The wrapper branch at :18617-18618 and the inline paragraph/control/revision helpers at :18253-18337 have the same metadata-loss risk. The final hyperlink reconstruction at :18673 uses only the original paragraph's link list.

Q-S961-INT-357 records the actual ordinary conversion observation. The retained `q356-preparation-diagnostic.rs` and its stdout/stderr under `.claude/scratch/F-X349-current-api-20261120/` show both field forms returning `Ok(Some)` with `rId1`, normalization returning `Ok(())`, and the prepared owner still carrying that link. On source181e37e1 the simple form writes `!x\n\n`. The complex form writes image syntax. F-X349 Q356 separately repairs the latter by retaining structured link segments until final Markdown rendering. That correction does not repair the simple field's earlier projection loss.

This design repairs the accepted projection and its actual relationship consumer. It does not extend parser admission, field scalar fallback, editable hyperlink inventories or source normalization.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X395 and Imported simple-field hyperlink metadata, Q-S961-INT-357. The registered story has size M, dependencies F-X337/F-X349 and regression gate. F-X349 supplies the repaired typed-field and Markdown-context semantics required by A4/C1. INT has reconciled the sole shared dependency record.
- `docs/hld/10-bindings-spec.md`, Word chart text export, paragraph beginning Word Markdown, at :5338 onward. Text must read as written, with actual code, marks and physical owner boundaries retained.
- `docs/hld/10-bindings-spec.md`, The PyO3 lifetime problem, accepted-view run-order paragraph at :157-163. Simple-field text and wrapper text need not become newly addressable run handles.
- `docs/hld/10-bindings-spec.md`, Native Word facade stability, and the paragraph beginning `Document::set_hyperlink_url` at :1918-1933. Links inside simple fields remain outside the story-link editing inventory.
- `docs/hld/04-opc-and-packaging.md`, The package, paragraphs covering staged field caches and ordinary save at :49-60. Projection must preserve retained source and must not refresh caches during export.
- `docs/hld/08-rendering-spec.md`, Word revision views at :2129 onward and Stored field annotations at :1154 onward. Accepted layout has its own field/source projection and must keep field roles and caller source facts across joins.

Read the canonical design command, risk-routing and differential-testing references. HLD06 Semantic HTML and Markdown projection is a PresentationML contract, not a new Word requirement. Its source-preservation guidance does not authorize changing slide code.

## Approach

Keep `accepted_view()` and `accepted_view_with_field_owners()` signatures unchanged. Both use one private projection policy. An accepted child paragraph contributes its runs, its actual hyperlink descriptors and its rebased owner boundaries together. No consumer should rebuild hyperlink destinations from text or insert rendered Markdown into the model.

Use the existing local `runs`, `links` and `inline_boundaries` machinery. Add a local owned hyperlink-source registry initialized from `self.hyperlinks`. When appending a child projection, register its link descriptors once and translate child run ranges into the same registry coordinate domain as the existing enclosing links. Final reconstruction reads that registry rather than indexing only `self.hyperlinks`. Preserve the full `HyperlinkSpan` metadata through cloning, including anchor, tooltip, doc location, extra attributes and opaque child bytes. Only the returned view has rebased run ranges. No mutation reaches the original descriptors or source.

The proposed private helper in existing text.rs is:

```rust
fn append_accepted_projected_paragraph(
    runs: &mut Vec<CT_R>,
    links: &mut Vec<Option<usize>>,
    hyperlink_sources: &mut Vec<HyperlinkSpan>,
    boundaries: &mut Vec<usize>,
    projected: (CT_P, Vec<usize>),
    enclosing_link: Option<usize>,
    preserve_field_owners: bool,
)
```

It appends the already selected child view in order, preserves the current field/wrapper boundary behavior, offsets each admitted child link and supplies an enclosing link only according to the precedence rule below. Zero-run children create no new visible text or link wrapper. Select span indices while visiting actual child run indices, using the current first-covering-span selection. Do not index output storage through an unchecked child span, add a new refusal to these infallible getters, or turn malformed source into newly accepted XML.

Route direct simple fields and smartTag/customXml child views through this helper. Refactor the existing `append_accepted_inline_paragraph`, `_revision` and `_control` helpers to carry the link registry and the existing preserve mode as well as runs/boundaries. Use their existing accepted owner order for both projection modes instead of selecting a separate run-only path in the default-mode projector. Keep other callers of `append_accepted_control_runs` and `append_accepted_revision_runs` unchanged.

A direct `SdtContent::Run` containing an unchanged simple field must use the same expansion as a direct paragraph run. Extract that existing per-run branch to one concrete private `append_accepted_projected_run` helper with the run, enclosing link, preserve mode and the same four output vectors. It has two real callers, the paragraph loop and the control loop. Do not build a new parser or synthesize and clone a paragraph per ordinary run. Nested controls and accepted revision paragraphs pass the same state recursively. Existing table/row/cell fallback in synthetic inline controls retains its current flattened-run policy. Actual block controls continue through existing body/cell block traversal and their physical paragraphs.

### Mode-specific projected shapes and compatibility

This repair intentionally changes some flattened exporter run vectors. It does not change physical source runs, `accepted_run_paths`, `source_runs`, `Paragraph::run_count`, `run_path`, `run`, `run_mut` or `edit_run` selection. A flattened link interval is an exporter coordinate, never a new physical edit address. Do not compare the old modes by requiring identical internal shapes. Record each Base mode's actual shape separately, then assert each fixed mode's own link ranges against the result runs it actually returns.

| Existing branch | Base default mode, false | Base boundary mode, true | Planned shape and compatibility obligation |
|---|---|---|---|
| Borrowed no-owner fast path, text.rs:18554-18566 | Original paragraph borrowed | Original paragraph borrowed | Unchanged storage/shape and no added boundary or parser call |
| Ordinary direct run, changed/scalar/simple Field not eligible for source expansion, complex Field | One cloned original run when materialization is needed | Same direct carrier behavior | Unchanged carrier and current-cache authority, metadata mapping only |
| Direct unchanged parsed simple field, :18631-18651 | Already expands the recursively projected result runs | Already expands result runs with field boundaries | This append is metadata-only when descendants use unchanged-shape branches. Its child vector can change if a newly expanding nested control/revision occurs below it |
| Direct smartTag/customXml wrapper, :18601-18618 | Already recursively expands its parsed child view | Already expands child view with owner boundaries | This append is metadata-only for unchanged child branches. Changes from deeper newly expanding branches propagate to its output and must not be mislabeled metadata-only |
| Direct `SdtContent::Run`, :18097 and :18299 | Retains one Field-containing run | Retains one Field-containing run | An eligible simple field now contributes its zero/one/multiple accepted result runs in BOTH modes. Ordinary/noneligible/complex carriers remain as before. Link label ranges must follow the expanded runs |
| Accepted revision paragraph, :18349-18350 versus :18262/:18279 | `accepted_paragraph_runs` returns source-path runs, retains simple Field carriers and skips raw wrapper owners | Recursively projects paragraph, already expanding direct simple fields and wrappers | Default mode can gain simple-result runs and previously omitted accepted wrapper content. Boundary mode changes only for newly expanding descendants. Both retain insertion/moveTo order and omit deletion/moveFrom |
| SDT paragraph and nested SDT/revision descendants, :18098-18100 versus :18300-18305 | Recurses through borrowed accepted source runs, without the full child paragraph/wrapper projection | Recurses through inline helpers and paragraph projections | Default mode can expand simple fields and gain accepted wrapper content in descendant paragraphs. Both modes expand an eligible direct SDT Field run. Propagate links and offsets at every returned child edge |
| Empty/omitted owner, RawXml not recognized as an accepted wrapper, synthetic inline table/row/cell fallback | Existing omission or borrowed flattening | Existing omission or synthetic fallback | Keep existing admission, ordering and fallback. No new block-in-inline interpretation. Actual block tables/controls still visit their physical paragraphs through existing block traversal |

A decisive two-run fixture puts an unchanged simple Field directly in an inline SDT run, with literal `!` in result run0 and linked `x` in result run1. Both Base modes currently contribute one Field carrier through that SDT branch. Both repaired modes contribute two result runs and link only the actual x run. The same field in an accepted revision paragraph is different: the Base default branch retains its carrier, whereas the Base boundary branch already recursively expands it. Tests must distinguish these facts. A source wrapper inside that revision can be absent from the Base default vector and present in the boundary vector. Restoring its admitted accepted characters in default output is an intentional additional output correction, with exact expected source text and retained RED provenance.

The semantic invariant is selected accepted content, not vector length. Where the old branch already rendered accepted content, preserve its actual characters, source-kind behavior, effective result formatting, drawing order and current-field decisions. Where default mode previously skipped an admitted wrapper, explicitly expect that wrapper's accepted characters/drawings to reappear according to the same source owner policy, rather than claiming byte-identical old output. No physical owner or parser domain changes.

For a newly expanded Field carrier, preserve its formatting inheritance: existing enclosing run properties supply the base and each result run's explicit properties override it, including false bold/italic/strike and code-style selection. Prove actual effective output against the pre-expansion Field route under the same styles, rather than comparing only raw CT_RPr equality. Use existing property merge semantics in existing code. Do not alter formatting of a direct branch that was already expanded merely to make two vectors look alike.

`simple_field_source` remains guarded by `field.is_unchanged()`. Explicit parent scalar assignment/clear and current-child changes must still select the original existing current/prepared Field route when old source is not authoritative. Do not expand a stale source simply to recover a hyperlink. Test same-owner publication, cache-equal typed replacement and child changes that preserve enclosing identity, alongside unchanged parsed source. A newly flattened cached-result vector must not silently replace a layout-computed PAGE/REF/SEQ decision.

Joined layout is a real affected consumer, not a metadata-only exemption. The carried prefix at engine.rs:5289 uses `accepted_view`, the join inserts at projected run positions at :159, and :2867-2888 treats Field text and ordinary Special items differently for character starts. Actual field computation/preparation also depends on Field carriers at :12890-13018. Qualify a multi-run SDT/revision field in that prefix and suffix on both sides of an accepted paragraph-mark join. Compare selected visible field value, effective properties, exact text/drawing order, resolved text/source intervals and the following ordinary suffix position on the same deterministic layout input. Link offsets must use the actual flattened export axis, while layout source intervals and field roles must keep their own existing physical/source axis. Run-index equality across the two axes is not an acceptance criterion.

If exposing expanded result runs to the existing joined-layout caller discards a required Field computation/source role, preserve that role at the existing layout join/preparation boundary using its existing field-aware `project_paragraph_runs` and stored/computed-cache preparation paths. Do not recreate a Field from its displayed label or change ordinary special-item counters to compensate. A focused engine.rs caller repair is allowed only for this demonstrated projection-shape integration effect. The semantic and coordinate controls below are mandatory either way. If existing private mechanisms cannot preserve that contract without a new public API or owner/provenance model, stop at a revised design with the concrete blocker rather than relaxing the controls. No layout regression or repaired layout result has been executed in this design pass.

A9 uses an explicit ASCII coordinate control before adding special items. Put ordinary P before the nested owner and Z after it. The unchanged simple field has two accepted result runs, ! then x linked through a real relationship. Visible accepted characters are exactly `P!xZ`. A direct inline SDT Field contributes Base false/true shapes `[P, Field, Z]`, while its repaired exporter shape is `[P, !, x, Z]`. In an accepted revision paragraph, Base false retains `[P, Field, Z]` and Base true already expands `[P, !, x, Z]`. These are source-derived expected fixture shapes to verify, not observations executed here. The physical source Field path and ordinary neighbor paths must remain the same in every view. For this ASCII control, the selected Z glyph's logical character interval is `[3, 4)` on the actual joined visible-text axis, whether the prefix and suffix originated in one paragraph or an accepted paragraph-mark join. Assert the actual source owner interval separately from that logical interval.

Add an effective-formatting leg with bold on the original Field carrier and explicit bold=false, italic=true on the x result run. ! keeps inherited bold and x keeps the explicit false/italic override. Add an outer HTMLCode leg separately and retain exact code bytes/mark events rather than conflating a code style with a bold flag. A drawing leg inserts one third result run containing a resolvable inline drawing after x. Its output order is `P`, !, x, picture, Z, with exactly one resolved media item and unchanged visible characters `P!xZ`. The drawing adds a projected run and no logical text character. Resolve actual geometry/source positions in deterministic layout, not just the cached run vector.

Finally add typed no-break hyphen, soft hyphen and positional tab inside the field result beside literal controls. Assert the exact F349 semantic scalars and code-vs-literal result, but compare layout source intervals to the existing selected Field route and physical suffix owner, rather than assuming every displayed special glyph has an ordinary-run source character. Retain the ordinary Special offset controls unchanged. A separate current-value leg uses a layout-computed PAGE or REF result distinguishable from its stored cache and a real parent scalar override/clear plus nested child update. The selected computed/current value and field source role must survive the join, with the explicit override retaining its existing precedence. These bounded legs share the multi-run fixture and are not an unrestricted cross product.

Existing enclosing hyperlinks keep precedence where they already cover a run. A child hyperlink supplies metadata where no enclosing link covers that run. This preserves the established outer-link behavior at text.rs:18650 while repairing lost child links in unlinked result regions. Two child runs with different destinations retain different registry identities even when their labels match. Source overlap is not permission to emit nested HTML anchors or nested Markdown links. Preserve the original nested source unchanged. This is an explicit recommended compatibility policy, not a claim of Word or python-docx parity.

Audit EPUB's existing caller: `referenced_hyperlink_ids` at `crates/rdocx/src/epub.rs:1901` currently inventories only the original paragraph's links, whereas `render_paragraph_projection` at :2519 consumes `accepted_view().hyperlinks`. Change that ID inventory to read the same accepted projection, so newly preserved field links resolve through the existing part relationship map. Keep `safe_absolute_url`, external relationship kind checks, diagnostics and unsupported-anchor policy unchanged. This is a correction to the existing consumer of the shared view, not new EPUB hyperlink functionality.

HTML/Markdown join code already offsets result hyperlinks in `rdocx-html/src/lib.rs:212-235`. It should consume the repaired spans unchanged. Retain its separate block and cell traversal. Change it only if a discriminating join test proves an actual missed offset. No HTML/Markdown syntax change is planned beyond using F349's already repaired context handling.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Accepted link/run alignment | `CT_P::accepted_view`, `accepted_view_with_field_owners`, text.rs:18542-18699 | Both modes preserve accepted link semantics on their own returned run axes. Shape changes are enumerated above, Markdown boundaries remain separate | Original, repeated held-source read, fresh projection, reopened source |
| Direct and nested field expansion | `simple_field_source`, `run_wrapper_paragraph`, direct projection branch | Only the existing unchanged parsed simple-field source is expanded. Changed/scalar fields retain the existing Field route | Imported, child/scalar change, normalization, reopen |
| Wrapper and owner joins | `boundary_owners`, wrapper branch, `append_accepted_inline_*` | smartTag/customXml, controls, insertions and moveTo retain accepted order. Deletion/moveFrom stay absent | Zero/one/many owners and nested owner combinations |
| Native HTML and Markdown | `Document::build_html_input`, `to_html_fragment_with_diagnostics`, `to_markdown_with_diagnostics`, document.rs:55605-55708 | Build input includes all external main-part hyperlink relationships. Emitter safe URL policy remains authoritative | Same document before/after read and save/reopen |
| Direct HTML crate | `to_html_fragment`, `to_markdown`, emitter paragraph content and Markdown paragraph collection | Caller supplies `HtmlInput.hyperlink_urls`. Actual IDs, not labels, select destinations | Both projection modes and actual parsed link events |
| Paragraph joins and table/control paragraphs | `body_blocks`, `join_accepted_paragraphs`, `cell_blocks`, `push_control_blocks`, html lib.rs:174-269 | Deleted paragraph marks join at real run offsets. Block controls and table cells expose physical paragraphs | Prefix/suffix links, accepted paragraph join, nested cell/control |
| EPUB | `Document::to_epub_bytes`, `epub_hyperlinks`, `referenced_hyperlink_ids`, `render_paragraph_projection` | Inventory and render consume the same accepted links. Existing URL/refusal policy remains | Actual XHTML destination/label and decoded characters |
| RTF and ODT | RTF scan/write at :616/:1025/:1038, ODT scan/write at :461/:1629 | These consumers read projected runs and flatten links under existing loss policy. Do not add link export or change unrelated diagnostics | Same accepted text/order/properties and current diagnostics |
| Layout join and image/chart readers | engine.rs:5289 and `join_accepted_layout_paragraphs`, html `paragraph_chart_ids`, document `visit_accepted_drawings` and picture-position scans | Projected run shape may change in the named nested branches. Preserve selected characters, effective formatting, drawings, actual field decisions and joined source/character coordinates | Separate Base/fixed shape records, same semantic drawing order and qualified joined layout/text/source intervals under deterministic fonts |
| Python, WASM, CLI | Python Document `to_markdown`, WASM `to_html`/`to_html_fragment`/`to_markdown`, existing convert arms | Delegate to Native/exporters. No new binding, parameter, stub or related-story traversal | Final installed/binding/CLI union on the same package |
| Native field/text handles | `FieldRef::cached_result`, `cached_display_segments`, Paragraph/Document text and existing run paths | These are text/property readers, not a new inner-link reader/editor. FieldRef borrows the field | Held/fresh allowed borrows, scalar replacement and save/reopen |

`story_links`, `set_hyperlink_url` and `remove_hyperlink` explicitly exclude inner simple-field links. This story must not make a new editable link inventory, reinterpret a saved public ordinal or promise mutable inner-link handles. Immutable/mutable run lookup still uses the existing physical accepted run paths, not the flattened exporter run ordinal.

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Public projection getters | Existing `accepted_view(&self) -> Cow<'_, CT_P>` and `accepted_view_with_field_owners(&self) -> (Cow<'_, CT_P>, Vec<usize>)`. No new parameters, defaults or errors. Borrowed no-owner fast path stays borrowed | text.rs:18542-18566 | Direct ordinary paragraph remains unchanged. Each mode preserves child link IDs over its own actual projected result runs |
| Existing imported source domain | Read only already-admitted simple-field/wrapper/control/revision content. Qualified alias, ancestor namespace and opaque sibling handling stay with current readers | `simple_field_source`:17703, `run_wrapper_paragraph_in`:17499 | Prior-deletion fixture, self-contained and inherited relationship bindings, accepted nested owners |
| Link authority | Existing outer span wins on covered runs. Inner span survives elsewhere, rebased to accepted child runs. Missing or unsafe external URL leaves its label under existing exporter policy | Existing outer assignment :18650, emitter safe map :235 onward, EPUB safe map :460 | Distinct outer/inner IDs and URLs, same label, empty/missing map, unsafe target |
| Fields and current values | An unchanged parsed simple source may expand. A changed field must not borrow stale source or resurrect old links. Explicit scalar override/clearing retains existing semantic fallback and F349 current-child/parent authority | `simple_field_source` checks `is_unchanged`, F349 plan preparation/fallback contract | Real cache change and clear, fresh/held valid reads, source/reopen comparison |
| Source and publication | Queries do not publish or normalize model/package state. No-op save preserves field raw bytes and relationships. No insertion, move or XML placement policy changes | HLD04 The package, current getter signatures | Exact source bytes and source owner identity before/after repeated projection/export/save |
| Facade reach | Existing text/property fields and run paths remain unchanged. No new inner-link mutation API. A snapshot projection remains a snapshot after later source mutation | HLD10 :157-163 and :1918-1933, FieldRef definition run.rs:241 | Physical-path control with mixed direct/control content, existing handles before allowed edit |
| Compatibility | Intentional behavior corrections in link metadata/destinations, nested flattened run shapes and previously omitted accepted wrapper content in default mode. Physical handle paths and public signatures stay unchanged. Record actual layout/export consequences in final SemVer union | Current published getter behavior and Q357 decision | Exact output RED/GREEN, no release-version decision here |

Numeric units, rounding, bounds and Python `None` conversions are inapplicable because no numeric API or parameter is added. XML creation/relocation is inapplicable because this is a read projection. Existing parser well-formedness, namespace and admission checks stay unchanged. Source preservation does not claim a new schema validator or native Word qualification.

## Dependency readiness

F-X337 is `done` in BACKLOG at drafting. Its genuine LOCAL provider checkpoint is the INT-recorded integrated2b941326, with approved plan and pending final rider debt. Recheck actual consumer Base ancestry before implementation. No Git action was performed in this drafting pass, so ancestry was not newly authenticated here.

F-X349 is an explicit implementation dependency in revision2, alongside F-X337. A4/C1 and the full4642 control require its repaired typed special/literal semantics and Q355/Q356 Markdown context on the implementation Base. Its design approval and private prototype do not make it an implemented provider. It remains unclaimed while the all-design barrier is open. F349 does not formally depend on F395, so this adds no cycle. Before F395 starts or claims, F349 must have actually completed the normal gate or an explicitly approved genuine LOCAL dependency-prefix checkpoint, with its reviewed integrated implementation an ancestor of the F395 Base. Without that evidence F395 remains blocked for implementation even after design approval. Coordinate the final exact contract and actual source pins rather than importing a private prototype as a completion waiver. Root reports the isolated Q356 source8dae4acf passing the original4642 Native body, exact seven-case guard, public field test and four focused HTML checks, with independent0D0S0N. These are bounded F349 observations, not F395 GREEN or formal approval/completion. No formal feature readiness or F349 completion is inferred from the prototype. The shared HLD14 dependency row now matches this two-provider contract.

Canonical design source pins read in this pass: text.rs `77b779b18603be968129a57f3a2323505a147ac854ee03e5beeb1c2b28c5a20f`, html lib.rs `ca7f8bc99bf44828b9f667091589d53480499a7b5201454a53afe78bd5886d99`, epub.rs `f08880f1dc4b4a77a697c96ad5f26e864161568ee3417d38af4c0d04ebba40f7`. The diagnostic source is `4053b06a47eff83f1d187d0c426e5bf37a29170a9200f930bf477d4d8c9f0349`. Re-pin at claim. Current Git/status verification is deferred to the authorized integrator because this drafting lease expressly excludes Git operations.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Parsed simple field containing literal ! then link x/rId1 to https://example.invalid/, retained del id40 authorPrior | Original/prepared owner has link. Accepted view retains rId1 over x. Markdown is `\![x](https://example.invalid/)` plus paragraph ending, HTML has literal ! then anchor, never an image | Lower, HTML, Native Markdown | `simple_field_hyperlinks_survive_accepted_projection_and_export` | Exact original diagnostic retained, actual old-source RED and fixed GREEN due |
| A2 | One nested simple field plus smartTag/customXml, inline SDT and accepted insertion/moveTo paths, with deleted/moveFrom neighbors | Same visible link label/destination and order. Deleted link labels never appear. Each mode maps links to its own actual returned result runs, without requiring equal Base shapes | Both getters and exporters | `nested_simple_field_links_keep_accepted_owner_order` | Applicable integrated regression union |
| A3 | Distinct enclosing and inner link IDs, unlinked prefix/suffix, two same-label child links with distinct URLs, empty link | Outer link keeps its existing covered-run precedence, uncovered child destinations survive, no nested anchors, no link emitted for no content | Lower and actual HTML/Markdown | `simple_field_link_precedence_and_empty_scopes_stay_explicit` | Final reader checks on actual events |
| A4 | Bold/italic/strike and code label, code ! before link, typed and literal special characters from F349 | Exact original character/mark semantics and tabs, code ! stays raw inside code span. Field physical boundaries remain | HTML/Markdown, Native text | Existing4642 body and seven-case guard plus bounded link/code discriminator | Reuse actual F349 controls only on authenticated unchanged integrated inputs |
| A5 | Field link before/after deleted paragraph-mark join, table-cell/control paragraph and a nested accepted owner | Link start/end indices match actual accepted runs after offsets. Destination and label survive complete output | html body/cell joins and field-aware layout coordinates | `simple_field_links_keep_joined_paragraph_offsets` | A9 deterministic joined-layout controls and final layout union, no automatic baseline update |
| A6 | Same package exported repeatedly, saved/reopened, then same-owner scalar cache assignment/clear or existing checked cached-run replacement | Query leaves original source/model/relationships unchanged. New reads use existing current authority, old snapshot remains its old value. Native text/FieldRef display controls and reopened output agree with the selected state | Lower, Native, save/reopen | `simple_field_link_projection_is_read_only_and_uses_current_result` | Source preservation and existing handle/atomicity union |
| A7 | Actual package relationship map with two inner destinations and missing/unsafe controls | EPUB relationship inventory resolves precisely the accepted link IDs and XHTML keeps supported destinations. HTML/Markdown keep their existing URL allowlist. RTF/ODT characters remain unchanged | EPUB, Native HTML/Markdown, RTF/ODT | `epub_resolves_hyperlinks_from_accepted_simple_field_results` plus text controls | Existing export/package union |
| A8 | Ordinary no-wrapper paragraph, scalar-only authored field, invalid/refused owner preparation control | Borrowed fast path stays borrowed where applicable, scalar fallback remains literal, refused preparation does not guess links or mutate source | Lower/F349 exporters | Existing fallback/ordinary controls plus direct lower assertion | Scoped gate and final risk union |
| A9 | Multi-run simple field directly in an inline SDT and separately in insertion/moveTo, prefix/suffix neighbors and actual accepted paragraph-mark join. Include outer bold/code and explicit child false properties, current child/parent cache edits, modeled special items and one resolvable drawing | Record Base false/true and fixed false/true shapes separately. Fixed output preserves selected characters and effective per-run formatting, current field value/roles, one drawing in source order, source intervals and following suffix position. Field-carrier expansion must not disable computed field authority. Physical run paths/handles still select the same original owner | Lower, actual Native HTML/Markdown/EPUB and layout join/image consumers | `nested_field_projection_shapes_preserve_semantics_and_joined_layout_coordinates` plus original-owner path control | Deterministic font mode, positioned text/source/drawing assertions and final layout/export union, actual results pending |

All Q357 promises map to A1-A8. Q358 maps to the branch inventory and A9, with A2/A4/A5/A6 retaining their nested, formatting, join and authority obligations. There is no contributed PR or external issue acceptance to replace. No native-produced parity result, current new RED/GREEN, performance claim or broader F349 acceptance is asserted.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Simple versus complex reference, real ordered owner and relationship map | Same literal ! and hyperlink after Q356 | Fixing only Markdown syntax or mistaking scalar !x for a linked result |
| C2 | Zero/one/two links and direct/nested simple fields | Correct accepted label ranges and each distinct destination | Retaining only first link or using equal labels as owner identity |
| C3 | Wrapper inside field and field inside wrapper/control/revision | Metadata follows the same accepted runs in both modes | Patching only the direct Some(content) branch |
| C4 | Insertion/moveTo alongside deletion/moveFrom, same boundary | Existing accepted order and omissions | Walking physical stored runs or reviving deleted links |
| C5 | Enclosing external span plus different child span and bare child text | Documented enclosing precedence, child link on uncovered runs | Arbitrary last-wins overlay or nested anchors |
| C6 | Plain ! versus code ! and marked/link/code transitions | Escape applies only where Markdown would read an image | Escaping every exclamation or hiding marks in prerendered strings |
| C7 | Accepted paragraph join, cell and block-control paragraph | Correct offsets and one actual destination per accepted scope | Correct metadata in standalone paragraph but wrong joined range |
| C8 | Held original model plus retained projected snapshot, fact-changing scalar/typed replacement, clear, reopen | Current source selection honored, snapshot independence, exact source retention before mutation | Persistent stale projection or borrowing old simple source after change |
| C9 | EPUB accepted-ID inventory versus ordinary Native all-rels map | Same supported inner URL reaches actual XHTML/Markdown | Lower metadata GREEN while real EPUB has no target map |
| C10 | Direct SDT Field with two result runs versus same Field under an accepted revision, both getter modes | Distinct Base shapes recorded, correct fixed link interval and selected semantic payload on each actual axis | Treating default and boundary mode as historically identical or assuming the SDT path is metadata-only |
| C11 | SDT/revision field in carried layout prefix, accepted paragraph join, ordinary suffix, drawing and modeled special/literal controls | Actual selected value and effective properties survive, drawing stays once/in order, source spans and suffix coordinates use the correct physical/field authority | Replacing computed field behavior with stale cache or applying ordinary Special offsets to former Field source coordinates |

Use bounded combinations rather than every Cartesian product. Direct main-body and a table/control paragraph prove shared traversal. Related-story export expansion, synthetic invalid block-in-inline grammar and new link editing are outside this story. RTF/ODT and image/chart readers need run/order compatibility controls, not new link support. Layout earns focused deterministic semantic, positioned-coordinate, field-role and drawing controls because expanded carriers can change what reaches shaping and field preparation. Metadata-only branches have the narrower compatibility assertions in the branch table. No unrelated layout redesign or baseline update is authorized.

## Rejected alternatives

- Patch Markdown only. HTML, EPUB and nested accepted owners would still lose the same metadata.
- Escape every !. That changes code and leaves destinations missing.
- Render hyperlink strings inside the lower view. The model would contain syntax instead of typed text and marks.
- Reparse/save the whole document or refresh field caches during export. This violates read-only authority and source preservation.
- Change `story_links` to expose inner links or broaden parser admission. Neither is needed to preserve an already admitted projection.
- Retain two separate collectors for Markdown and HTML. Their owner order and link behavior would diverge again.

## Test plan

The **test gate is regression**. Add modules/cases to existing test entrypoints only, no new test binary or source file.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New lower cases in existing text.rs tests for A1-A3/A5/A8/A9 | Identical source fixtures against actual Base and fix, separate mode-specific shape records, IDs/ranges/metadata/boundaries and unchanged physical source paths |
| local scoped | regression | Existing html lib.rs tests extended with A1/A3/A4/A5/A9 | Actual Markdown/HTML accepted characters, effective formatting and link events, resolvable drawing, real relationship map and source no-mutation witness |
| local scoped | regression | Existing Native regression entrypoint case for A6 | Public text/Markdown/HTML, same package save/reopen, held snapshot versus current reads under Rust's allowed borrowing |
| local scoped | regression | Existing engine.rs test module or existing Native regression module, A9 | Deterministic layout for nested SDT/revision multi-run field before and after an accepted paragraph-mark join. Assert actual selected cache/computed value, effective properties, text/source ranges, drawing/media identity and suffix position, not just raw run count |
| local scoped | regression | Existing epub.rs tests for A7 and bounded RTF/ODT controls | Actual decoded XHTML URL/label, same accepted characters, no false consumer agreement |
| local scoped | regression | Original `markdown_adjacent_code_runs_read_as_written` and exact seven-case character guard | All4642 existing expected character/mark results and exact tab/kind controls unchanged |
| local scoped | regression | Meaningful mutants on repaired append paths | Dropping child links, wrong offset, lost nested SDT/revision path, lost inherited properties/current field authority and enclosing precedence each compile and fail a named semantic assertion, exact restore |
| feature gate | regression | `/verify --scoped F-X395`, independent `/microscope F-X395 --working` | Actual relevant checks and zero-finding review, no worker full suite |
| final sprint | integration and compatibility riders | `/verify --full` and consolidated export/Python/WASM/CLI/package/SemVer union | Real affected installed consumers, unchanged samples/hashes and policy inputs |

No external parity claim is needed to establish this registered regression. If a final native Word or external-reader comparison is adopted by the sprint union, retain its actual producer/version/input/output provenance and pending status. Library-generated DOCX and internal save/reopen do not qualify as native Word evidence. Do not rerun unaffected full suites per worker.

## HLD impact

- `docs/hld/10-bindings-spec.md`: In Word chart text export, immediately after the Word Markdown owner-boundary rule, state preservation of admitted simple-field inner hyperlink metadata through accepted views and joins, with existing enclosing-link precedence and URL policy. Describe intentional nested exporter-carrier expansion and recovered default-mode accepted wrapper content without equating it to physical run-handle indexing. In the accepted-view run-order and Native hyperlink editing paragraphs retain existing physical path/handle behavior and the explicit simple-field edit exclusion. Coordinate the same paragraph with F349 instead of restoring its stale field-character omission.
- `docs/hld/08-rendering-spec.md`: In Word revision views, state that accepted paragraph joining preserves selected field/cache computation, formatting, drawings and source-coordinate authority when exporter projections flatten nested carriers. Distinguish the physical/layout source axis from flattened hyperlink indices. Do not change ordinary special-item offset or tracked-view semantics.

No HLD04 update is needed because source/save policy is unchanged. HLD14 story registration already exists and remains the integrator's shared record.

## Risk routing

- Shared semantic behavior with multiple consumers: same-input lower/HTML/Markdown/EPUB comparison and explicit RTF/ODT/layout compatibility controls, A1/A4/A5/A7/A9. Recovering default-mode wrapper content and expanding nested Field carriers are semantic output changes, not metadata-only bookkeeping.
- Layout, pagination, line breaking and text shaping: apply HLD08 Word revision views and field-source guidance. A9 uses deterministic fonts and asserts actual positioned text/source ranges, effective properties, selected field value/roles and drawing order through accepted joins. Run applicable layout/raster/schema riders once in the final integrated union. No system-font baseline or automatic baseline update.
- Cached read facts or projections: source/current authority, actual same-owner cache replacement/clear, held snapshot and fresh/reopened checks, A6. No persistent projection cache is introduced.
- Compatibility and collection ordering: explicit enclosing-link precedence, source encounter order, zero/one/many child links and actual range offsets, A2/A3/A5.
- Public API of a published crate: behavior changes for existing doc-hidden projection getters and exporter outputs, including the mode-specific projected shapes and newly visible accepted wrapper content, no signature change. Final integrated packaging/dry-run/size and SemVer riders remain due, not per-worker publication.
- Imported-data projection: admitted source variants, absence and scalar authority accounted for in A2/A6/A8. No new raw XML entrypoint.
- Grammar/scope/empty collection: preserve existing owner admission and deletion policy, empty controls/links and nested legal positive controls, A2/A3/A8.
- Parser/serializer adjacent preservation: no parser or serializer edit is planned. If implementation earns one, apply the router's HLD04/HLD06 reading and exact opaque-subtree round-trip rider before accepting that diff. Existing source-preservation assertions remain mandatory regardless.

## Hash harness

Expected unchanged across all seven existing samples and49entries. Do not re-record a baseline. The intentional linked-field output, named projection-shape changes and recovered default-mode accepted wrapper content have their actual deltas stated in the labelled behavioral commit at completion. Any affected sample delta must be separately explained and independently reviewed. Final integrated harness runs once under the sprint gate. No rendering baseline is proposed.

## Implementation checklist

- [ ] Reconcile the two-provider dependency metadata, authenticate actual F337 and F349 completion or approved passed LOCAL provider checkpoint plus integrated Base ancestry, and retain the final F349 contract/source revision acknowledgment.
- [ ] Reproduce the simple-link loss with real owner and relationship preconditions, preserving actual RED logs.
- [ ] Implement one child-run/link/boundary append policy across direct fields, wrappers, controls and accepted revisions in existing text.rs.
- [ ] Record exact Base/fixed false/true branch shapes and qualify expanded SDT/revision fields, effective formatting, current-cache/field decisions, drawings and joined coordinate effects under A9.
- [ ] Preserve enclosing-link precedence, invalid-owner fallback, physical source paths and bytes, and ordinary/field character policy. Name intentionally recovered accepted wrapper text instead of calling every output unchanged.
- [ ] Align EPUB accepted-link ID inventory with its actual accepted render projection.
- [ ] Execute A1-A9 local discriminators, actual mutants and original exact Markdown tests without expectation edits. Retain mode-specific Base observations and investigate any layout integration failure without changing ordinary special-item counters.
- [ ] Update the bounded HLD10 paragraphs, pass scoped verification and independent microscope, retain final union debt.

## Contract closure

Every promised operation uses an existing callable. The only new signatures are private projection helpers in existing text.rs. Import/read uses existing CT_Document/CT_P readers. Native export uses the existing methods in the consumer map. Save/reopen uses `Document::to_bytes` and `Document::from_bytes`. Scalar and checked typed replacement tests use existing low-level Field assignment and `set_cached_runs`, without inventing a Native inner-link setter. A FieldRef is immutable and borrow-bound, so tests may not claim it stays live across an illegal mutable borrow. Hold the source model and a separate returned snapshot, then re-fetch Native handles after the supported edit according to existing invalidation rules.

Fact-changing publishers include low-level `cached_result` assignment/clear, `set_cached_runs`, normalized child/cache publication and original source reparsing. The `simple_field_source` unchanged predicate remains the authority boundary. General story-link mutation cannot edit this imported inner owner and is explicitly excluded. Physical immutable/mutable run-path control uses mixed direct/control content and checks the selected source owner and unchanged neighbors, without treating projected exporter ordinals as edit addresses.

Q358 revision closure explicitly distinguishes metadata-only child appends from nested branches that change exporter carrier count/kind and from default-mode branches that recover previously omitted accepted wrapper content. A9 requires actual semantic/effective-property/drawing/current-field and joined-coordinate checks. It does not require old modes to share a vector shape or expand physical handle inventory. The previous metadata-only layout rationale is withdrawn. Independent contract pass1 remains a nonzero historical report, and independent successor pass2 is complete with0defects,0smells,0nitpicks.

No new numeric, XML placement, general XML validation, timing or resource-budget contract is introduced. Metadata is retained once per accepted link source, not by cloning every descriptor for every run. Existing depth/work limits and parser error policy remain. The authored draft claimed no F395 execution, native comparison or approval evidence. The later approval below supplies design readiness only. Scope, mechanism and consumer inventory are drafted, with implementation details subject to independent design review and source re-pin. Required F349 semantics now have an explicit formal dependency rather than an unstated prototype assumption. Its actual provider gate and shared dependency metadata remain prerequisites.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-357 | F-X395 A1-A8, coordinates F-X349 A1-A4 | Preserve admitted inner hyperlink metadata throughout accepted owner/paragraph joins. Recommend keeping existing enclosing-link precedence and source/scalar policies as specified | INT adopted the repair in the shared Q357 note. INT approves this design and adopts the existing enclosing-link precedence under the standing ruling, with its factual source and controls explicit for review. No user question is needed under the current design instruction. Independent contract pass2 is clean. Actual new RED/GREEN, independent implementation review and final evidence remain pending |
| Q-S961-INT-358 | F-X395 A2/A4/A5/A6/A9, F-X349 composition and layout union | Name actual mode-specific carrier expansion and recovered wrapper content, preserve physical source handles separately, and qualify observable semantics/positions before implementation acceptance | INT adopted revision under Q358. Draft1 and nonzero pass1 retained. Revision2 supplies branch inventory and concrete compatibility controls. Independent contract pass2 is clean. Actual execution and implementation review remain pending |


## INT design approval, 2026-11-20

INT adopts independent contract pass2,0defects,0smells,0nitpicks. The preserved first draft and nonzero pass1 remain evidence. Q358 is resolved in the contract through explicit mode-specific projected shapes, physical-versus-export coordinates and concrete semantic/formatting/field/layout/drawing compatibility controls. Approval does not assert F395 RED/GREEN or a repaired product.

F337 and F349 are explicit providers. F349 design approval and the private representative are insufficient to start F395. Actual provider completion or an explicitly approved and passed genuine LOCAL checkpoint, reviewed integrated ancestry and the sprint all-design barrier remain implementation prerequisites. Complete A1-A9, source/read-only/current/save-reopen, exporter/layout, mutation, scoped verification, independent implementation microscope and final integrated riders stay pending. No public API, parser admission, physical handle inventory or49hash baseline changes are authorized.


## Current provider readiness for claim, 2026-11-25

INT confirms F337 and F349 completed their approved genuine LOCAL provider checkpoints with all named final debt retained. F337 integrated2b941326, F349 integrated8772dec0 and provider checkpoint2da2a9de are actual ancestors of the current canonical source. F349's full and affected reviews, actual4642 local reader, fourteen mutation families, scoped gates and reviewed integration apply through its final lowerfcaf074d, HTML emitter192a41, Markdown2bf63316 and tests d9072a18. The reopened Q927 enclosing-target fix is integrated. Actual new-reader target events and full final acceptance remain pending.

The implementation Base must be the new canonical claim commit, preserving that source ancestry. Earlier design-time source pins and all-design-barrier statements are historical. The S96.1 approved-story implementation ruling permits this dependency-ready claim. The owner must acknowledge the current contract, repin actual functions/callers on this Base and retain all A1-A9 shape, formatting, current Field/layout/source, drawing, exporter and physical-handle discriminators. No design or product scope is broadened by this readiness record. F395 implementation and qualification have not yet occurred.


## Q-S961-INT-934, distinguish deferred revision input from exporter projection

Register under S96.1 F-X395 from independent revision-projection contract pass1 D1. Actual Base LOWER2 stops at the test assumption that a fresh imported insertion already has physical accepted_text P!xZ. The ordinary revision reader deliberately defers simple Fields and the actual physical text is PZ. The earlier materialized-revision shape descriptions do not qualify this fresh deferred input. Preserve the original failed premise with zero semantic RED credit and keep the original imported fixture unchanged.

INT adopts the bounded existing-reader caller adjustment. In existing append_accepted_inline_revision, filter Insertion and MoveTo before materialization, clone the selected revision once, and call its existing physical_content_paragraph_mut. On Ok(Some), append that actual semantic paragraph through the common owned run/link/boundary policy in both modes. On Err or None, retain the original revision's existing nonmaterialized accepted fallback for that mode. Do not unwrap, expose a new getter error, retry through unscoped parsing, force an unchanged/source flag, widen accepted revision kinds or mutate the input. Already materialized current paragraph/cache state remains authoritative and must not be reparsed from stale raw XML. Preserve the existing simple_field_source unchanged guard, real reader context, work limits and authoritative errors. No materializer or parser-domain change is approved.

The fresh fixture records original physical PZ, raw bytes, model and physical paths, then independently requires returned P!xZ and the actual hyperlink range/destination in both fixed projected modes. Preserve the original before/after input observations and qualify both deferred and already materialized current-value states. A named unavailable-materialization control proves the infallible fallback without fabricated Source facts. No fixture priming or source normalization is allowed. This explicitly supersedes the original revision branch table and A9 materialized-only Base assumptions for fresh deferred imports, while retaining every A1-A9 output, layout, drawing, current-authority and final qualification obligation. Actual direct/SDT Base mode observations and unvisited later rows remain distinct.

This is a private projection-caller amendment within the approved scope, adopted after the ended independent source-contract review. It does not assert repaired projection GREEN or approve a product fault in the deferred reader. The running F395 owner must acknowledge this amendment before affected implementation. NextQ935.


## Q-S961-INT-936, retain actual wrapper projection namespace context

Register under S96.1 F-X395 from independent production qualification pass1 D1. The exact ancestor-bound wrapper inputs declare the real relationship namespace. Fixed projection reaches all14 rows and the correct characters, but six wrapper rows lose rel_id and retain r:id as opaque metadata because run_wrapper_paragraph receives only w. The original raw wrapper capture does not currently retain an established inherited scope operand accessible to accepted_view.

INT adopts retaining and forwarding the actual captured wrapper scope, including local shadows, through a bounded concrete handoff. Raw bytes remain verbatim, physical paths and current input remain unchanged. Do not add declarations to fixtures, infer meaning from the prefix r, promote extra attributes, weaken namespace qualification, introduce a global cache or invent Source authority. Before the parser-adjacent repair, amend this sole contract with the exact representation, read/clone/query/write consumers and replacement/invalidation policy, then obtain clean independent contract review. Preserve the exact ancestor case and add self-declared, alias and foreign-shadow controls. The current direct/control/revision fix remains preserved. Namespace retention implementation is not yet authorized by this factual ruling.

## Q-S961-INT-937, qualify the unavailable-reader control with a real typed error

Register under S96.1 F-X395 from independent production qualification pass1 D2. Actual old-source semantic materialization accepts the literal unknown-entity sequence, so the expect_err fixture fails before fallback assertions. It earns no unavailable-path or semantic RED credit. Preserve that failed source and actual result.

INT adopts a normal typed-cache error candidate drawn from the existing simple_field_header_preserves_early_missing_and_late_empty_error_order test: valid XML Field/cache content containing w:sz with qualified w:val equal to q. Use the normal imported deferred insertion reader and unchanged real source context. Initial revision admission must actually succeed and its existing clone materializer must actually return Err before testing the two infallible getters against the original nonmaterialized fallback. If either premise differs, preserve its real frontier and award no fallback credit. No parser/entity policy change, forced Source, fabricated error, resource-limit premise or fixture priming. The available-materialization positive and current-cache controls remain separate. NextQ938.
