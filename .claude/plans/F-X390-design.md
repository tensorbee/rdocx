# F-X390, Carry supported bookmarked heading boundaries during comparison

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X389
**Test gate**: regression

Approved sole design with actual integrated F389 LOCAL provider consumed at0d0832db and checkpoint75ed7392, including transitive F388 completion. The S96.1 approved-story ruling permits this dependency-ready claim while unrelated drafts remain. Final public, native Word, schema, resource and sprint acceptance remain pending. Historical approval and source observations below retain their original epochs.

Current worker implementation at comparison66f5, Documentbd87 and revision092 has applicable scoped local regressions, strict Clippy0, independent microscope7 at0defects/0smells/0nitpicks and eight independently classified meaningful mutations with exact restoration. This is a sprint-final-acceptance preparation. Root integration, canonical F359field18db and newer Document/provider reconciliation, focused integrated checks and all named final riders remain pending.

## Problem

The source at comparison.rs:22552 closes whole changed paragraph runs only when complete Field ownership and cross-input disjointness allow it. FieldBalance::Uncarried at :22623 blocks a run with an ordinary hyperlink beside a plain paragraph that becomes a bookmarked heading. Its surviving matched pair reaches compare_complex_paragraph at :18104 and refuses differing boundary structure. Issue453case3 and the donor D12/D13 expose this frontier. They are historical reported claims and pinned inputs, not a current executed RED.

The required repair is a source-qualified replacement of the individual bookmark-transition pair, not permission to carry the whole adjacent hyperlink run outside its old Field contract. Current ordinary moves still call refuse_moved_markers at :13017. F359/F371 TOC normalization and identity provenance do not authorize holding the same bookmark twice in a pending comparison.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-X390/Q-S961-INT-142 and intake B07 B08 B09 B11 B15 B16 B17, M, regression, with the approved genuine LOCAL F-X389 dependency registered after independent provider review.
- `docs/hld/03-architecture.md`, Owned publication and causal paths, actual source/physical owners and staged transactions. No model ordinal or TOC registry grants XML ownership.
- `docs/hld/04-opc-and-packaging.md:2102-2128`, qualified source spans, raw/namespace and owner-relationship preservation, staged Accept/Reject postconditions and immediate-input atomicity.
- `docs/hld/10-bindings-spec.md:3256-3315`, actual all-story revision resolution/listing, comparison options/diagnostics and source-preserving candidate postconditions, plus the existing comparison default/ignored-value sections.
- `docs/hld/12-testing-strategy.md`, regression and round-trip taxonomy, composition/source provenance, source-built installed and actual native Word qualification.
- Approved `.claude/plans/F-X388-design.md`, retained-cell aligned source admission and same-tc Accept/Ids observer, genuine LOCAL gate. Approved `.claude/plans/F-X389-design.md`, actual cell emitter extraction/source-witness and terminal body/block no-in-chain-leaf projection. Exact observed hashes are pinned in SOURCE-PINS.
- `.claude/plans/F-X359-design.md`, surviving-heading-fragment TOC reuse, and `.claude/plans/F-X371-design.md`, simultaneous TOC identity-registry remap. Their scopes remain separate from comparison carry.
- Retained intake `.claude/scratch/S96.1-github-intake-20261117-1`, HANDOVER, ADDENDUM1 and final MANIFEST2. PR454 verified head b2d894224884a174cae7e7727aac6e3bd5bdd4e4, released base eb980e94c8ae1f8b42612f918482bc627e0141a0. Algorithm donor comparison.rs:21735-21793 is separate from the exact thirteen-pair test at verified-head `crates/rdocx/tests/regression_test.rs:24982-25117`. Use decoded verified Git blobs, not historical raw-media attempts.

## Approach

### A source-proved pair, with old complete-field priority

Keep the old accepted-run discovery/close/grow first in replace_changed_paragraph_runs. Never relax FieldBalance::Uncarried, complete-field validation, marker disjointness or refuse_uncarried_field_owners. Only an actual matched pair outside an accepted range may enter the new admission helper:

```rust
struct HeadingBoundaryPair {
    original: usize,
    edited: usize,
    sources: [String; 2],
    bindings: [NamespaceBindings; 2],
}

fn heading_boundary_pair(
    position: usize, aligned: &Alignment,
    original: &[Option<&CT_P>], edited: &[Option<&CT_P>],
    original_signatures: &[String], edited_signatures: &[String],
    metadata: &Metadata<'_>,
) -> Result<Option<HeadingBoundaryPair>>;
```

Require actual paragraph inputs, differing option-aware signatures and source-proved bookmark gain/loss. Exactly one side has no bookmark definitions. The other has one or more complete, properly paired whole-paragraph bookmark scopes with unique actual ids/names. All selected starts precede the first actual run, all corresponding ends follow the final actual run, with stable nested order. Zero actual runs is a separate supported empty-range case. IDs retain existing admitted i32 semantics, including any admitted signed value. No new numeric parsing, rounding or allocation policy is imposed. Missing, malformed, partial, crossing, ambiguous or duplicated marker ownership declines the new domain before publication.

The input remains a paragraph with its actual properties. The comparison need not invent an effective-style or heading classifier. Heading1/Heading2/custom style strings and existing outline levels are preserved data. The safe structural bookmark gain/loss rule applies to the same supported paragraph payload even when its style name is not one of the built-in heading names. This is no style API, TOC rebuild or new bookmark assignment operation.

Both selected paragraphs must be free of actual Field payloads/events, simple-Field shells, hyperlink envelopes, inline controls, revisions, comment ranges/references and genuine unsupported boundary raw. The exact marker raw children and root-attribute carrier are permitted and must correlate to the actual model. Ordinary runs retain the existing source-qualified publisher's payload checks, including retained unknown run attributes/children. Source significant comments/PIs/CDATA or opaque interchild gaps decline this new domain. Literal text inside an actual qualified text leaf is not a gap. Unknown foreign lookalikes do not become Word markers. Complete/partial Field cases remain separately covered through the old accepted-range path and refusals.

Do not replace the adjacent hyperlink paragraph whole merely because it lies in the same changed run. It stays matched and reaches its existing supported Run/Word/Character and owner-graph comparison. If that neighbor independently requires F389's admitted terminal hyperlink route, it uses that actual provider path and record. No whole edited hyperlink shell is adopted as source for this heading pair.

Before admitting the new pair, require its actual marker id/name sets disjoint from the ENTIRE opposite input's relevant actual story inventory, including nested cells/controls and held tracked views. Retain the existing direct containing-owner comment/bookmark inventory as well. A stable same id/name moved to another heading, a producer-renumbered _Toc name, or a duplicate nested outside the direct pair cannot authorize replacement. This check is refusal authority only. It never allocates, renames, strips or supplies a carry proof from a TOC registry.

Decline a new pair if either side could be picked up by ordinary pair_moves through an equal unmatched opposite-side signature elsewhere. This prevents an otherwise unmarked repeated paragraph from being silently reclassified as a move by the new split. Ordinary pair_moves and refuse_moved_markers remain unchanged. The existing marked-move refusal applies when actual alignment selects the bookmarked owner as the move. A bookmarked owner kept matched while an unmarked neighbor moves retains its existing successful route. Reordered transitions with disjoint new/retired identities and unambiguous actual alignment can use the new pair. Scope tests distinguish those states, instead of claiming all moves become supported.

Capture actual source strings and actual parent bindings for the two admitted physical CT_P keys from the active SourceSnapshots while Metadata is read-only. Require both root/source records to match those same owners. Clone only those admitted strings/bindings. A missing source yields None, not guessed serializer authority. No borrow into source_frames survives mutable ID/emission work. No complete story XML clone is added.

Rewrite the admitted entry as `(Some(old), None)` then `(None, Some(new))`. Give it NO carried-Field credit and preserve all later held-owner checks. On a nonqualifying input preserve the old matched path and original Result. Old accepted ranges remain first, and no caught old publisher error can retry this new route.

### Whole-story refusal inventory with actual existing grammar

Add one comparison-only concrete source query inside the existing document.rs source-owner module:

`pub(crate) fn comparison_bookmark_keys(xml: &[u8]) -> Option<(HashSet<i32>, HashSet<String>)>`

It reuses the actual existing modeled_story_event, story_element_sdt_context, qualified attribute resolver and XmlElementFrame policy beside bookmark_marker_spans at document.rs:22495. It has a different real purpose: complete tracked-view id/name occupancy for comparison refusal, not the existing accepted-view marker-removal spans. The old bookmark_marker_spans function and all its existing source-copy/cut callers at :17440/:17468/:42715 remain unchanged, so new name decoding or visibility policy cannot alter their first errors. No general visitor/callback, trait, generic, new module or public published API is added.

The query scans exact source bytes with inherited namespaces already closed by the actual comparison caller. It includes modeled qualified bookmark starts and ends from both insertion/deletion tracked views and accepted content. Opaque ancestors, foreign/unqualified lookalikes and wrong typed-control placement supply no active identity. Require unique complete pairs and names for this new proof. Missing marker ids, missing start names, unmatched end ids, significant marker child content, partial/crossing pairs or unavailable namespace/typed proof return None. End markers require their actual matching id, not a fabricated name attribute. Decode owned id/name values through the existing qualified parser policy, preserving their original raw lexical source separately. Any source parse/qualification failure also makes this optional NEW-domain proof unavailable. It never catches a Result from an existing comparison publisher or turns a failed proof into success. This optional predicate owns no existing mandatory Result: it may decline on its own scan/qualification inability, but cannot intercept an existing read-limit, resource, field scan, source-frame, original publisher or allocation failure. Such actual existing operation failures continue on their original paths and retain their original first error. Its own completed scans and clones are actual work, never free-work receipts. No source-validation, reader receipt or budget is waived.

In compare_body, compute this optional pair of inventories once from the ACTUAL original/edited body-source inputs and their real bindings, through the existing qualified story wrapper. The same actual source frame feeds nested physical cells and controls, so no synthetic tc/sdt ancestry is invented. A cheap source-byte bookmarkStart presence screen can avoid constructing this new optional proof on bookmark-free stories. That screen grants no identity or admission and accepts false positives only as extra work. The original source is never skipped. Store only the two actual key sets in an optional operation-local SourceSnapshots field. Other SourceSnapshots builders initialize it unavailable and cannot invent keys. An unavailable inventory declines this new admission. The record is popped with its actual story/source frame, with no persistent cache or cross-story reuse.

Build/read this once per actual source frame, not per candidate pair, and never reconstruct whole story XML from model values. All real scans/namespace/typed-control reads and admitted pair clones count as work under existing source/resource gates. There is no clone-free, unchanged timing, new allowance or constant-cost claim. Final F286 and original comparison ratios/counters stay mandatory. Existing supported unrelated/opaque routes retain their exact old behavior when this NEW domain is declined.

### Actual record handoff and cell provider reuse

F390 extends the then-implemented private replace_changed_paragraph_runs result to:

`Result<(Alignment, CarriedParagraphs, Option<TerminalHyperlinkPair>, Vec<HeadingBoundaryPair>)>`

The existing F389 terminal witness stays intact. Body/control assemblers consume the actual heading records by original/edited index and preserve their original owner ordering and complete coverage. There may be zero, one or many disjoint admitted heading pairs in one operation. Consume each source record exactly once per side. A duplicate/out-of-order/missing correspondence is an atomic error, not equal-text matching. Existing publishers own paragraph shell/properties, preserve_run_source, tracked_paragraph_children, mark_previous_paragraph and final_paragraph. Actual source bookmark raw children remain the lower writer's retained bytes in their proved slots. Validate the generated selected marker count/order, qualified ids/names and exact source raw attributes/values against that side's record before final owner assembly. Permit only the existing necessary namespace closure, never rewrite source marker spelling or rebind an opaque QName/value. No marker is rebuilt from its decoded id/name.

F390 owns a later extension of F389's ACTUALLY implemented cell emitter, not a future hook in the provider:

```rust
fn compare_cell_aligned_from_xml(
    original: &CT_Tc, edited: &CT_Tc, location: &str,
    metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>, original_xml: &str,
    aligned: Alignment, carried: &CarriedParagraphs,
    terminal_pair: Option<&TerminalHyperlinkPair>,
    heading_pairs: &[HeadingBoundaryPair],
) -> Result<String>;
```

This borrow points to local owned source records, never Metadata. Existing F388/F389 routes pass an empty slice unless an actual F390 pair was admitted. The new same-count cell dispatcher positively recognizes the heading transition BEFORE the unchanged indexed branch, passes the actual records to this same source-validating emitter, and reuses its root/gap/anchor/leaf/final-p validation. All ordinary structural input still uses the provider route. Noneligible indexed pairs retain the exact provider's error/output path with no catch/retry. Validate each actual heading record inside this emitter as in body/control, before final concatenation, prefix-sum offsets, cell root restoration and proof publication. Do not duplicate the full cell framework, edit row.cells/grid/span/omissions or broaden F293/F375 classification.

The selected pair has no hyperlink shells. The unchanged neighboring hyperlink comparison retains its actual source/graph policy. F389's terminal witness/restorer remains independently consumed when present, with no record conflation. New heading records perform source-correspondence/marker validation, not an unobserved claim that a model writer already proved every lexical namespace obligation.

### Marks, properties, empty cardinality and source projection

For a nonterminal pair, deletion sees the following insertion as the next retained owner. It emits a normal deleted paragraph. The insertion has a later kept paragraph/table and emits its existing insertion mark. Accept removes old content/mark and retains the new heading. Reject retains old content/mark and removes inserted content/mark into the next owner. At a true container end, the existing trailing rule marks the just-emitted deletion with insertion as well, retaining the new final terminator. No dummy paragraph is added and no earlier retained owner is marked instead. Actual section/property and cell final-p policies remain those of the provider/current publishers.

For an isolated nonempty plain/heading transition beside an UNCHANGED hyperlink neighbor, the two new whole owners contribute exactly4revisions:2deletion and2insertion, one content and one mark on each side. Multiple whole-paragraph bookmark scopes stay in the same content revision, with2marker elements per source pair. This count is independent of Run/Word/Character because the admitted heading pair is whole-paragraph publication. When terminal no-ignore Heading1 versus absent style differs, the existing final property writer adds its actual pPrChange, giving5for that minimal fixture. A separate mark-formatting difference adds its rPrChange. These are planned source-derived expectations, not executed counts.

For an empty plain/empty bookmarked paragraph, one side has no content wrapper and the marker-only side still has one actual tracked group. Planned base count is3, with2markers for each bookmark scope. Terminal property differences add the separately required property record. Never assert a content wrapper exists solely from flattened nonempty text or waive a dropped marker because text is empty. Zero/one/many surrounding paragraphs, zero/one/many bookmark scopes and repeated payloads have separate tests. Invalid/malformed zero-p cells remain outside this domain.

D12/D13 and reportercase3 have a CHANGED neighboring hyperlink paragraph. Assert the four new whole-owner revisions separately. Freeze the applicable old-source neighbor-only result for each granularity and compare its exact pending neighbor XML/actual revision membership with the fixed result's neighbor. The complete count is that independently asserted unchanged-route count plus4, not a guessed universal total. Every actual whole-story snapshot and resolution count still needs literal membership and both destinations. Character keeps F291's scalar shape, never donor compaction. Default and explicit Run outputs must match.

Ignored formatting uses the already documented final_paragraph_properties_xml policy, not a new exact-raw equivalence. No-ignore cases assert actual original/edited heading pPr, mark rPr and section values. Ignored cases assert the stated existing policy projection and independently record whose raw properties remain. Ignored Fields keep the original cache/owner, including footer NUMPAGES, and a supported hyperlink outside the Field must still change.

### Real paired-textbox observer consumer

Whole-paragraph publication uses immutable Metadata through paragraph_children_xml at comparison.rs:18744, so these two emitted heading owners append no LeafPublication. Existing source leaves elsewhere must never be cleared to make that true. Actual paired textbox projection at :24298 uses Accept/Ids and can have nonempty preceding and later leaves around this NONTERMINAL pair. revision.rs:2792 currently refuses merging whenever any leaf is active. F388 handles same-tc chains. F389's separate body/block helper handles physical terminal pairs only. Neither contract grants the nonterminal body/block case required here.

F390 owns this narrow new private XmlTree preflight alongside those implemented helpers:

`fn observed_replacement_pair_without_leaves(&self, parent: usize, child_slot: usize, state: &RenderState<'_>) -> Option<[usize; 2]>`

Require Accept/Ids, all actual observed elements qualified whole t/delText under qualified runs, two contiguous semantic qualified p children under the SAME actual qualified body or proved block sdtContent, first p carrying its selected deletion mark and second p carrying its selected insertion mark which Accept retains. This case has a later real content owner and is separate from F389's terminal pattern. No observed leaf may intersect either paragraph. Source pPr cardinality/position, inherited control grammar, interparagraph and internal nonchild ASCII-whitespace restrictions match the provider's bounded observer policy. All selected descendant validations remain in the actual ordinary renderer. A significant opaque gap, crossed table, missing partner, in-chain leaf, Reject/other scope/nontext-root or wrong control context retains the old guard at its original site.

Use the current ordinary merged-paragraph renderer. There are no newly rendered observed chain leaves to shift. Earlier proofs keep their normal existing parent/root shifts. Later sibling proofs get their existing actual per-sibling append offset AFTER the merged string is appended, not a guessed premerge or whole-buffer shift. Preserve both RenderState constructors and F388/F389 ordinary/observer guards. Actual same-tc cells use F388 transport without this new body/block admission. Do not generalize arbitrary chains, add a global flag or weaken the separate Reject property-replacement refusal.

Require real VML and DrawingML paired-host fixtures with NONEMPTY actual preceding AND later captured source leaves, repeated text and x:unknown metadata. Assert actual observer input, zero pair intersection, actual merged owner, every retained mapped slice/source identity and no temporary revision leak. Add in-chain, foreign/opaque, other-scope and later-sibling offset negatives. If the actual required source produces in-chain leaves, keep refusal and return for independently reviewed design, never drop the fixture or clear proofs. Root registered/adopted this source-supported nonterminal outside-leaf composition direction as Q-S961-INT-204 in the four shared records. That engineering direction is answered. Independent full F390 contract review is still required. It is not a claim of an executed runtime bug or pass.

## Consumer map

| Consumer | Actual operation and result | Policy/source owner | Required lifecycle |
|---|---|---|---|
| Main and related body projections | compare_body -> source frame -> replace_changed_paragraph_runs and actual whole owner publishers | Physical source roots, full story marker keys, existing held/move/Field guards | Pending XML/snapshots, both resolutions, save/reopen and subsequent compare |
| Direct/nested block controls | compare_control_from_xml actual block content alignment | Same current frame inventory and qualified source keys, existing sdtPr/placement refusal | Same values/markers/graphs and atomic failure |
| Physical/typed-controlled cells | compare_cell_from_xml -> implemented F389 cell emitter | Provider source/carriers/gaps/anchors/leaf offsets/final p, actual new witnesses | Both destinations, unchanged neighboring cell/grid and native final-p |
| VML/DrawingML paired hosts | Actual capture and resolve_story_xml_with_leaf_ranges Accept/Ids | No in-chain new leaves, proved nonterminal two-p body/block exception, existing tc/terminal helpers | Real earlier/later maps, actual temporary selection and source restoration |
| Marker inventory | New comparison-only document.rs query reuses actual source grammar | Refusal-only full tracked source keys, no TOC provenance grant | Unique/duplicate/malformed/held/opaque/alias cases |
| Native | compare/compare_with_options, story_revisions, all/by_author/date/id resolution | Existing package staging, defaults/errors/selections | Literal per-owner packages and actual counts, held/fresh snapshots |
| Python | Existing installed Document.compare/revisions/accept_all/reject_all/selectors | Same effective options, conservative changed-package publication | Same inputs, actual tuples/counts and held-handle success/refusal |
| CLI | Existing compare and revision list/accept/reject commands | Existing arguments/options/output, actual owner graph | Saved outputs reread by Native/Python |

Native signatures stay compare(&mut self, edited:&Document, author:&str, timestamp:&str)->Result<Vec<ComparisonDiagnostic>> and compare_with_options(..., options:&ComparisonOptions)->Result<Vec<ComparisonDiagnostic>>. accept_all/reject_all take no public operand and return Result<usize>. story_revisions returns the actual owned all-story snapshots. Existing author/date/id APIs and matching/invalid-selection atomicity remain.

Python keeps compare(edited:Document,author:str,timestamp:str,*,granularity="run",ignore_formatting=False,ignore_whitespace=False,ignore_fields=False,ignore_comments=False,ignored_stories=None)->tuple[ComparisonDiagnostic,...], revisions->tuple[Revision,...], accept_all()->int, reject_all()->int and existing selector methods. None/[] ignored_stories keep current semantics, invalid required None/bounds retain existing errors. No binding/stub, public native signature or CLI flag is added. No unit/rounding/Boolean numeric policy is changed. The new document helper is pub(crate) only, not a published public API. Intentional formerly refused support remains disclosed for SemVer/F321 and final consumer qualification.

## Behavior contracts and evidence

| State | Contract | Source/proving test |
|---|---|---|
| Plain <-> whole bookmarked heading | Positively proved disjoint actual source pair only, neighboring link remains matched | Existing replace_changed at22552 and new boundary_pair, A1/A2 |
| Same ids/names elsewhere | Opposite actual story inventory includes nested/held tracked owners, no duplicated authority | document source grammar and new query, A3 |
| Reordered/moved | Unambiguous disjoint transition allowed, exact bookmarked move and ambiguous renumbering retain original refusal | pair_moves885/refuse_moved_markers13017, A4 |
| Raw/source | Exact qualified marker/run roots, no unknown boundary loss or invented namespace context | lower text.rs21847/extra_xml and whole publisher18744, A5 |
| Field/comment | Complete carry priority, uncarried/partial/selected comment/source ambiguity refusal unchanged | field_balance/refuse_uncarried, A6 |
| Physical cells | Same actual provider emitter with explicit source record, old None/empty routes intact | F389 approved contract and F390 extension, A7 |
| Marks/properties | Real terminator/ordering and exact no-ignore values, current ignored projection | current final property writer18540, A2/A8 |
| Projection | Actual nonempty earlier/later leaves, no pair leaves, bounded Accept/Ids exception | actual consumer24298/guard2792, A9 |
| Public lifecycle | Actual snapshots and second compare empty independently of diagnostic tuple/repeat resolution | Existing Native/Python/CLI, A10/A11 |

### Exact existing selector and placement contracts

Native revision.rs:507-551 exposes accept_all/reject_all() -> Result<usize>, accept_revisions_by_author/reject_revisions_by_author(author: &str) -> Result<usize>, accept_revisions_in_date_range/reject_revisions_in_date_range(start: &str, end: &str) -> Result<usize> and accept_revision_id/reject_revision_id(id: i32) -> Result<usize>. Date endpoints retain inclusive RFC3339 instant behavior and existing invalid-range failures. A selected id acts on every actual element with that id, not every related mark/content element. The internal set-of-ids methods remain pub(crate), used by actual projection consumers, not newly exposed Python APIs.

Existing bindings are crates/rdocx-py/src/document.rs:15256/17336-17394 and python/rdocx/_rdocx.pyi:1223/1538-1546. Python exposes the same selectors with int counts, author: str, keyword-only start: str/end: str and id: int through the existing i32 extractor. No new conversion rule for negative ids, booleans or overflow is invented. Required None and invalid granularity/story/date inputs retain the actual existing binding error type/order. PyO3 errors still route through rdocx_to_pyerr. Native errors retain their original Result<Error> paths. compare stages its candidate, compares actual bytes and publishes only its actual successful changed package. counted_mutation retains its existing held-handle invalidation and zero-count/no-change rules. A10/A12/T12/T13 exercise held and fresh collections on both successful change and unchanged/refused operations.

CLI main.rs:1017-1090 dispatches revision list, revision accept/reject with the existing id/author/date selector and compare with its existing author/timestamp/granularity/ignore options to commands.rs. No new command, CLI default or output representation is added. Tests invoke these actual commands, then reopen their saved packages through Native/Python. They do not infer CLI execution from calling the native helper directly.

| Physical placement | Source type/payload and qualified order | Admission/check and exclusions | Proof |
|---|---|---|---|
| Actual w:body | CT_P owners among actual CT_Document body content, pPr at most once first, complete bookmark starts before runs and matching ends after runs | Existing story_content_spans/SourceSnapshots/body/model guards, new exact per-p source witness. Body sectPr stays its existing owner | A1/A2/A5/A8 |
| Actual block w:sdtContent | Actual inherited block CT_Sdt context, real paragraph payload and previous/following owner grammar | Existing typed control validation reaches payload, context is inherited through qualified transparent ancestors. Inline/row/cell controls do not become block from an ancestor name | A5/A7/A9 |
| Actual w:tc | Real CT_Tc content with tcPr, preserved children/whitespace and required final p | Actual implemented provider's source-validating emitter/root/final-p proofs. No row/grid change or fake outer body | A7 |
| Related story and paired projection | Actual qualified wrapper grammar and owning part relationships, same real source keys, qualified text leaves only for observer | Existing story wrapper/capture/root metadata and qualified host source validation. Body/block observer admits only exact Q204 pair, not arbitrary table/inline chain | A1/A5/A9/A11 |
| Markers and opaque siblings | Imported actual ids/names and retained raw spelling, only complete nested whole-paragraph scopes newly admitted | New source query is refusal identity, not serialization/schema authority. Opaque child/meaningful gap/partial scope declines new domain with original supported legacy route or refusal | A3/A5/A6 |

The source reader proves its actual well-formed event/namespace and typed placement policy, not general XSD validity or Word acceptance. Existing parser/SourceSnapshots owns actual model/source correlation, qualified root/attribute validation and raw-preservation boundaries. Existing publishers/lower writer own schema sequence and destination shell/mark/property placement. Pair restoration validates actual marker lexical/raw bytes and source-bound namespaces, not an invented QName serializer. Malformed separators, quoting, duplicate owned attrs, bad escapes/unbound qualified names and legal opaque source controls distinguish the layers without creating a general raw-XML API. Independent schema and actual Word checks remain final debt. F390 introduces no create/import/move/clone/repeat setter: compare is its only new-domain publisher. Ordinary moves and existing separate document producers retain their own old validation and refusal, explicitly tested rather than routed through a new generic validator.

### Contract closure

The actual compare call, body/block/cell assemblers, paired projection and native/binding/CLI resolution consumers above cover every new publication and actual subsequent comparison. New inventories are operation-local refusal facts prepared from the exact input source frame, never mutable Document projections or public getters. A candidate assignment creates a new comparison frame. No later document mutation updates or reuses this record. All original source-copy/cut producers retain their old scanner unchanged. Physical CT_P pointer and actual source/bindings correspondence, not a common collection ordinal, selects immutable and mutable owner use. Source snapshots are popped on the existing compare_body result path.

Current F390 has no worker to acknowledge a revision. All mechanism statements are proposed against the pinned current integrated source and approved, unimplemented provider contracts. All literal cardinalities/alignment expectations above are source-derived planned tests, not execution evidence. A wrong characterization requires a registered finding and reviewed contract revision while retaining the mandatory input. No new performance acceptance is proposed: real inventory scans/clones remain inside the unchanged whole-operation native/binding/resource costs, with final F286 thresholds and workloads intact. No diagnostic counter substitutes for correctness or public qualification.

## Dependency readiness

F390 remains approved and unclaimed at this reconciliation. Its formal provider F389 is implemented at0d0832db with approved genuine LOCAL checkpoint75ed7392. Transitive F388 integration9d6c70db and LOCALb43cdc96 precede the F389 claimBase. These source commits are actual canonical ancestors. The following paragraphs retain the approved provider gate requirements and final debt, rather than treating plan approval as implementation.

Proposed F389 LOCAL gate must preserve ALL its local A1-A11 and original source/test obligations. Execute actual source-qualified Native donor/reporter gain/loss, zero/one/many prefix, explicit cell witness/lexical graph, properties, source/Field/marker/held/error and public-native lifecycle cases. Its real nonempty VML/DrawingML preceding-leaf terminal observer and refused in-chain/scope/raw/grammar cases must pass, with actual F388 provider applicability. Perform pending-save/reopen and both independent resolved-save/reopen destinations, then actual Native subsequent comparison and story_revisions emptiness against independently asserted policy baselines.

Require actual identified old/fixed artifacts/configuration and safe process waits, meaningful compiled provider mutants, independent microscope passes to0defects/0smells/0nitpicks, ALL five HLD impact files BEFORE local scoped verification/preparation/prefix, original /verify --scoped F-X389, validated structured handoff and Root integration. The integrated implemented provider source must be an ancestor of F390's claimed Base. No F390-specific unused callback/field/parameter is added in F389 to qualify this gate. F390 owns its later real emitter signature and new observer source changes.

Final installed3.9/3.12, CLI, all13union, independent native/schema/Word16.115, resources/F286, hash49/seven samples, applicable WASM/publish/rustdoc/size, SemVer/F321, CI/full verification/review and final completion ledgers remain due. A LOCAL checkpoint does not close them. The independently reviewed F389 gate and formal edge were adopted before approval, and actual integrated LOCAL completion is now recorded. Claims use the S96.1 approved-story exception in WORKFLOW, without waiving any named provider or final gate.

F359/F371 and F348 semantics are preservation contracts, not fabricated provider edges or new comparison authority. F293/F375 row/cell-vector behavior is unchanged. A concrete source/mandatory-case conflict needs registration and contract review, not an implicit extra dependency or narrowed acceptance.

## Acceptance criteria

| ID | Exact setup | Observable contract | Consumer/local proof | Remaining final evidence |
|---|---|---|---|---|
| A1 | Exact D12/D13 and issue453case3 plus its inverse | New4whole-owner revisions separately asserted, neighbor's actual baseline route unchanged, literal marker/link/story destinations | Native heading_boundary_intake_pairs | All13union/installed/native |
| A2 | Nonempty/empty, 0/1/many whole bookmark scopes, zero/one/many surrounding paragraphs, terminal and nonterminal | Literal mark/content/property membership,4base or3emptybase plus actual property changes, legal retained final p | heading_boundary_cardinality | Schema/Word/public matrix |
| A3 | Same id/different name, same name/different id and nested/held/other-paragraph duplicate | New route declines and retains the authoritative original Result. Existing accepted-range success remains separate from newly admitted pair refusal, with no false distinct identity | heading_boundary_full_inventory | Installed same input |
| A4 | Reordered disjoint gain/loss, moved unchanged bookmarked heading, repeated signature ambiguity, exact producer-renumbered example | Required disjoint transition/inverse preserve literal source-index destinations while unmarked Keep owner moves. A separately qualified actual marked move and duplicate cases retain their old refusal. Matched marked owners with unmarked moves keep their old successful behavior, with no stripping/remap | heading_boundary_reordered_scopes | Native Word identity evidence |
| A5 | Alias/local-shadow/foreign QName, raw marker attrs/paired-empty form, opaque gaps/child, source missing/mismatch | Exact source raw marker/run/namespace facts on supported input, source-preserving legacy or atomic unsupported refusal | heading_boundary_source_owners | Actual schema/native source |
| A6 | Complete Fields around changes, partial Begin/End/simple Field shell, comments/references and ignore flags | Old accepted complete carry/Field budgets/disjoint comment guards and first errors unchanged, no unsupported retirement | heading_boundary_field_marker_bounds | Existing source/native corpus |
| A7 | Same-count direct/nested/typed-controlled cell, preceding table/control, unrelated cell | F389 source-validating emitter consumes actual new records, root/grid/tcPr/neighbors unchanged and final p valid | heading_boundary_cell_provider | Provider LOCAL/installed/CLI |
| A8 | Heading1/Heading2/custom pStyle/outline, distinct mark rPr/section, original opaque property | No-ignore literal accepted/rejected values, ignored existing policy separately asserted, no source stripping | heading_boundary_properties | Word16.115 |
| A9 | Real VML and DrawingML paired body/block replacement with nonempty preceding/later source leaves | Actual Accept/Ids merge, no in-chain observed range, exact maps/source metadata/later offsets, negative guard controls | heading_boundary_projection_maps | Installed/native-host source |
| A10 | All/by_author/date/id, unrelated held revision, partial mark/content selections, both actions | Existing count/selection/refusal and snapshot membership, immediate original/edited/held atomicity | heading_boundary_resolution_selection | Public installed matrix |
| A11 | Both destinations saved/reopened, then COMPARED AGAIN against respective policy baselines | Actual ZERO all-story revisions on both new comparisons, literal package/link/marker/model values independently correct | heading_boundary_second_compare | Same source-built installed39/312 +CLI |
| A12 | Default/explicit Run, Word, Character, each relevant ignore and exact reporter Word combined mode | Same effective public policy, Character scalar shape, original ignored NUMPAGES/cache, no diagnostics-only evidence | heading_boundary_public_options | Strict typing/stubtest/public suites |
| A13 | Final integrated source | 49unchanged hashes/seven samples, all native/schema/resource/SemVer/full gates | Local evidence does not discharge | F286/Word/CI/full verify/review |

For A11 take independent reopened copies of the same pending package. Accept one and Reject the other, save each and reopen. Native calls compare_with_options on each resolved result against its corresponding independently asserted policy baseline, using the SAME effective options, then story_revisions().is_empty(). Installed Python calls compare with those exact keyword options then requires revisions == (). CLI compares the resolved package and baseline, saves output, and revision list is empty with Native/Python reread agreement. Literal per-owner text, marker id/name/order/count/raw attributes, heading properties, relationship targets/type/mode and unrelated story/cell bytes are asserted separately. Repeating accept_all/reject_all is additional zero-count idempotence, not this second-comparison test. Ignore fields/formatting/whitespace never grants whole edited raw equality.

B07 maps A1/A2/A4/A7/A8. B08 maps A3/A5/A6. B09 maps A6. B11 maps A3/A4 and the exact preserved refusal below. B15 maps A10/A11 actual revisions independently of diagnostics. B16 maps A10/A12 and installed/CLI. B17 preserves the unavailable unreduced private pair as unavailable supporting history, with no request for user files, automatic bookmark stripping or invented native result.

### Literal input recipes

Use the actual verified donor regression_test.rs:24982 closure bodies. P(text) has xml:space=preserve. linked(before,text) is a p containing the prefix run followed by w:hyperlink w:anchor="target" with its real text run. H(text,id,name) is pPr/Heading1 plus bookmarkStart, actual text run and bookmarkEnd. around(middle)=P("Lead.")+middle+P("Tail.").

D12 is around(linked("See ","the site")+P("Old text.")) -> around(linked("Look at ","the site")+H("New heading",1,"_Toc1")). D13 is around(linked("See ","the site")+H("Old heading",1,"_Toc1")) -> around(linked("Look at ","the site")+P("New text.")). They are distinct gain/loss inputs, not exact inverses. Retain both default Run and Word+ignore_fields+ignore_formatting donor modes and source-qualified package construction.

R05 is exact issue453case3: P("Lead.")+P(t("See "),externalLink("the site"),t(" now."))+P(t("Old text."))+P("Tail.") -> P("Lead.")+P(t("Look at "),externalLink("the site"),t(" now."))+H("New heading",1,"_Toc1")+P("Tail."). Use its ORIGINAL minimal ZIP helper, rIdLink hyperlink relationship to https://example.com/ with External mode and original sectPr. Add the exact R05 inverse, not merely D13. Add cell/block/related-story versions using that actual relationship in each owning part.

Retain the exact producer-renumbered refusal: H("Alpha",1,"_Toc1")+P("First body.")+H("Beta",2,"_Toc2")+P("Second body.") -> H("New",1,"_Toc1")+P("New body.")+H("Alpha",2,"_Toc2")+P("First body.")+H("Beta",3,"_Toc3")+P("Second body."). The donor's shared-marker negative at regression_test.rs:25120 and current moved-marker refusal are separate negatives. Do not strip or silently reassign any id/name to make them compare.

The required source-identity reorder positive is [LinkA,PlainOld,KeepA,KeepB] -> [LinkB,HeadingNew(unique77,"_TocStable77"),KeepB,KeepA] and its exact inverse. KeepA and KeepB are distinct unchanged UNMARKED paragraphs, and every other payload/signature is distinct. LinkA/LinkB differ only in their plain prefix, preserving their real hyperlink owner. The source delete-first alignment at comparison.rs:22245-22328 followed by pair_gaps_by_kind:22466 yields planned pre-replacement entries [(0,0),(1,1),(2,None),(3,2),(None,3)] in both directions, with the appropriate Keep owner at each actual index. The matched pair at (1,1) is the mandatory gain/loss, not an optional refusal. Ordinary pair_moves handles only the unmatched unmarked Keep owner. The new split must not consume it or swap model ordinals. Assert exact pending membership and both literal owner orders after resolution, then actual subsequent comparisons. This is a source-derived planned alignment, not an executed observation. A paired unchanged bookmarked heading moved between two distinct retained paragraphs stays refused by the unchanged moved-marker law. Repeated plain signatures that could steal the new split into pair_moves also decline the new domain. Unchanged repeated text in actual source-leaf tests must still preserve occurrence identity when the source match is otherwise admitted.

F388 D01-D07 and F389 D08-D11 remain distinct final union inputs/debt. F390 does not claim them locally passed. All13retain both donor modes and actual revision/literal per-owner destination observations. Unavailable private real pairs and historical released-version errors remain attributed, never reclassified as current RED.

## Test matrix

| Case | Modes/state | Decisive assertion | Wrong repair rejected |
|---|---|---|---|
| T1 | D12/D13/R05/inverse, all3granularities | Actual four new owners/revision membership plus exact neighbor baseline, both literal destinations | Whole Uncarried run relaxation or gain-only patch |
| T2 | Empty/nonempty, one/many nested whole scopes, first/middle/final | Planned3/4base counts plus explicit final property records, exact2Mmarkers, legal terminator | Dropped empty bookmark or dummy p |
| T3 | Same id or name outside direct pair, nested control/table, held deletion | Existing atomic duplicate/move refusal and original source/held graph unchanged | Direct-pair-only or accepted-view-only inventory |
| T4 | Exact renumbered_Toc example and donor shared-marker negative | Refusal without strip/remap or source mutation | TOC registry treated as carry grant |
| T5 | Reordered disjoint transition/inverse and stable bookmarked move | Required reorder positive/inverse has literal actual index destinations, separate marked move has old refusal | Equal-text ordinal identity, waived positive or synthesized move scopes |
| T6 | QName alias/entity-spelled id, foreign prefix/opaque wrapper, marker child/gap | Correct active identity and source-exact preservation or original newdomain decline | Local-name parser, marker reconstruction or opaque loss |
| T7 | Complete Field carry vs partial/simple outside, changed comment/reference | Old successful owner route and exact first failure, no skipped checked reads | Broad FieldBalance::Uncarried relaxation |
| T8 | Different pPr/mark formatting, final property record, footer NUMPAGES ignored | Literal no-ignore values and existing ignored raw-source policy | Whole raw edited equality or formatting source overwrite |
| T9 | Same-count physical/controlled/nested cell | Actual source witnesses reach shared emitter before assembly/proofs, neighbors exact | Duplicate cell framework or hidden source side channel |
| T10 | Real VML/DrawingML earlier+later leaf maps and nonterminal pair | Observer actually reached with nonempty proof, exact later sibling ranges | Empty/cleared observer or premerge global offset |
| T11 | In-chain leaf/Reject/other scope/nontext/opaque grammar/table | Original guard and first error unchanged, ordinary empty-observer bytes identical | Generic observer bypass |
| T12 | All/author/date/id/partial selectors and held unrelated owner | Actual selected/unselected snapshots/counts/atomicity, no fabricated shared IDs | Resolves entire4from arbitrary one id |
| T13 | Native -> installed39/312 /CLI ->Native reread + second compare | Actual zero story revisions, literal owner package/graph agreement | Diagnostics-only or repeat-resolution proxy |

Risk-based coverage is bounded, not a Cartesian product. Every supported direction/link form/placement and zero/one/many state has a named discriminator. Detailed native source/refusal combinations coexist with public representative reporter/cell/control/related cases. Direct marker inventory read facts are not a new setter or imported-state clearing authority.

## Rejected alternatives

- Adopt the donor stack or relax FieldBalance::Uncarried. It would carry unrelated hyperlink/Field shells and duplicate identities beyond the new pair.
- Remove or renumber producer bookmarks. This violates preserved _Toc refusal and source identity.
- Use F359/F371 allocation/provenance as comparison authority. Those mechanisms do not permit duplicate pending definitions.
- Duplicate the full F388/F389 cell emitter or pre-add an unused F390 provider hook. A genuine actual provider and later consumer extension are concrete.
- Reconstruct marker XML from decoded ids/names or equal text. Neither preserves physical raw source/namespace identity.
- Broaden observer merging globally, clear leaves or waive the real nonterminal consumer. None supplies actual source occurrence maps.

## Test plan

| Timing | Category | Existing carrier/test | Required observation |
|---|---|---|---|
| Local old source | regression/characterization | heading_boundary_* in existing comparison/libtest entrypoint | Actual reached RED or existing success/refusal per input, identified source/artifact, no guessed failure |
| Local fixed | regression/round-trip | A1-A12 Native cases plus document.rs source inventory and revision.rs observer cases | Literal pending/resolved/reopened values/markers/graphs, actual source scopes, actual subsequent comparisons |
| Local sensitivity | regression/mutant | Re-pair heading, allow marker intersection, accepted-only inventory, drop source binding, broaden Uncarried, mark wrong previous owner, clear in-chain proof or miss later shift | Each actual compiled mutation fails its relevant assertion for its semantic cause, exact source restored |
| Provider prefix | workflow | Independently reviewed F389 LOCAL amendment and actual integrated completion | Source-qualified native/mutant/microscope/HLD/scoped/handoff and ancestor proof, all final debt explicit |
| Local completion | workflow | Updated exact5HLDfiles, independent microscope and /verify --scoped F-X390, prepare/integrate | Repeat to0defects/0smells/0nitpicks, real source/build/wait and metadata evidence |
| Final integrated | public | Source-built installed Python3.9/3.12, actual CLI, strict typing/stubtest and13union | Public options/values/held errors/revision tuples/list/count and literal destinations |
| Final integrated | native/schema | Actual Word16.115 session and independent producer/native/schema cases | Actual open/save/resolve/reopen and bookmark/link/heading observations, no self-generated native parity |
| Final integrated | union | /verify --full,49hashes/seven samples, F286 NativeAll/PythonAll/RSS/timing, applicable WASM/publish/size/rustdoc, three-host SemVer/F321, CI and /sprint-review | Once on final integrated identified source/artifacts, original resource/ratio/Field budgets retained |

The single gate is **regression**. Implementation and scoped Native qualification follow the approved source and ownership contract. The retained design and failed baseline epochs do not supply fixed-source outcomes. Future workers use pinned Rust1.97.1, --locked --offline --jobs2, RUST_MIN_STACK=8388608, an exclusive target and background logs with actual wait evidence. Use existing integration/libtest carriers, no binary fixture/new test binary, no cargo clean/baseline re-record and no worker whole-suite/oracle repetition. Only Root's permitted final CI push/dispatch exists, no publication/tag/main authority is granted.

## HLD impact

- `docs/hld/03-architecture.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/14-development-backlog.md`

All five are implemented before local scoped verification, preparation and integration. Current intent describes the actual implemented source/identity/observer mechanism. Final external qualification and completion ledgers stay explicit debt, not deferred HLD work.

## Risk routing

| Trigger | Exact added concern/final union rider |
|---|---|
| Parser/serializer | HLD04/06 sequence and preserved raw subtrees, actual source/QName/comment/paired-empty marker and namespace controls, original scanner callers unchanged |
| XML relocation/multiple contexts | Actual body/cell/block/related grammar, proper final p and inherited control scope, schema versus real Word distinct |
| Compatibility/shared semantics | Same source and owner-specific graphs across Native/Python/CLI, exact old neighbor route and selector semantics |
| Grammar/empty/imported states | Zero/one/many nested whole bookmarks, malformed/opaque/moved/held source refusals, before/after/reopen and inverse controls |
| Cached/paired projection | Actual preceding/later leaves, no in-chain authority, source-qualified mapped slices, ordinary constructors/guards retained |
| Contributed acceptance | Verified donor test path/hash, all mapped B rows, exact reporter/inverse and kept renumbering refusal, all13final debt |
| Public behavior/PyO3 | No new signature, changed formerly refused domain disclosed for SemVer/F321, installed typing/stubtest, applicable WASM/publish/.crate size |
| External native evidence | Actual Word16.115 producer/input/output provenance, schema/self-check cannot replace application qualification |
| Completion/adoption | Real provider amendment/edge/LOCAL completion and affected policy suite after status changes, no approved-only dependency completion |

No new module/file/trait/generic/feature/retained cache, font/layout/numeric engine or performance allowance is introduced. The helper inside document.rs performs actual new comparison refusal work in its current source-policy owner. It is not a public API or a generic framework. No read/clone/check budget, provenance or Source authority is removed to meet a threshold.

## Hash harness

Expected unchanged for all49immutableentries. No baseline re-record is allowed. Any unexplained existing sample delta blocks completion and needs a registered finding and independent review. Seven samples and final resource/native/public gates remain mandatory.

## Implementation checklist

- [x] Root registered/adopted the bounded nonterminal observer direction as Q-S961-INT-204, without runtime credit.
- [x] Independent full F390 contract review d05f2ce1 and bounded F389 LOCAL amendment review f8598475 reached zero findings, then INT adopted the provider gate and registered the genuine edge before approval.
- [x] Consume actually implemented/integrated F389 and transitive F388 LOCAL evidence before claim, recheck actual source pins.
- [x] Freeze actual old-source donor/reporter/neighbor-only and refusal observations, with exact literal expectations.
- [x] Add source-qualified tracked-view refusal inventory, retaining strict accepted-view/full-inventory scanner semantics under approved Q1173 context correction.
- [x] Add only disjoint admitted heading pairs outside existing accepted Field ranges, with actual owned source records and move/held constraints.
- [x] Feed actual records through body/control and F390-owned extension of the implemented cell emitter, no hidden side channel.
- [x] Prove exact marker/property/cardinality and real no-in-chain nonterminal projection including later leaves.
- [x] Complete eight meaningful compiled mutations with exact restoration, all5HLDupdates and independent zero-finding microscope with applicable scoped local evidence.
- [x] Preserve public/native/schema/resources/hash/SemVer/13union/final ledgers as pending until actual qualification.
- [x] Validate the sprint-final-acceptance worker handoff after the remaining cheap scoped checks.
- [x] Root integrates the reviewed worker while retaining canonical field18db and newer Document/provider changes, then qualifies the earned integrated union checks.
- [ ] Obtain the named final integrated public/native/schema/resources/hash/SemVer/13union/full-verification and sprint-review acceptance before completed status or delivery ledgers.

## Open questions

No new user product question is required under standing adopt-INT-engineering-recommendation rulings. This draft retains every original story/issue acceptance and kept refusal. Independent review may still identify a source or contract gap.

| ID | Affected F-IDs and A-IDs | Decision/recommendation | Status and exact authority |
|---|---|---|---|
| Q-S961-INT-142 | F390 A1-A13 | Source-qualified supported heading gain/loss, preserved ambiguous marker refusal and complete intake acceptance | Registration only in HLD14/current/backlog/plan, not approval or runtime credit |
| Q-S961-INT-204 | F390 A9/T10-T11 | Narrow nonterminal body/block Accept/Ids two-p exception, actual nonempty preceding/later leaves and no in-chain proof | Answered/adopted by Root in all four shared records, source-shaped design still requires independent review |
| No new Q allocated | F390 A7, F389 LOCAL | Proposed real F390-to-F389 dependency and bounded provider LOCAL amendment as specified above | Independently reviewed provider gate adopted and genuine edge registered by INT, no claim authority |

Approval follows actual clean full F390 review and prior adoption of the independently reviewed F389 genuine LOCAL gate with formal F390-to-F389 registration. At that approval epoch actual provider implementation and the then-applicable global gate remained blockers. Current F389 LOCAL completion is recorded above. Qualified old-source evidence records sixteen main semantic refusals, sixteen complete neighbor lifecycles,72 existing cardinality successes and six corrected BODY3 outcomes. Fixed-source, installed, independent native Word, schema and resource outcomes remain pending. If a mandatory case fails source characterization, retain it and revise through INT/independent review, not a silent scope reduction or invented provider completion.


## Approval provenance

INT approved the exact source-shaped mechanism assessed in full report d05f2ce1 after adopting the separately reviewed provider LOCAL gate f8598475. Draft SHA45a88cd8 and provider beforeimage a4751174 remain in custody. Approval changes status, dependency readiness and provenance only. The A1-A13/T1-T13 mechanisms, exclusions, public signatures, five HLD impacts and every final debt remain intact. Provider LOCAL capability was not completed at that approval epoch. The current actual checkpoint is recorded above.


## Current provider and source correspondence, 2026-11-27

F389 integration0d0832db and LOCAL metadata checkpoint75ed7392 are actual canonical ancestors. Current comparison4bed3ced, revision57bb and documentb128 retain that qualified provider. This reconciliation changes availability and private caller coordinates only, not the approved mechanism, A1-A13, test matrix, HLD list or final debt.

The actual provider replace_changed_paragraph_runs at25981 returns three outputs. F390 adds its planned fourth heading record and reconciles all three production callers and four existing F398 test callers. The current compare_cell_aligned_from_xml seam takes original, edited, aligned, carried, terminal_pair, location, metadata, diagnostics and original_xml in that order. Preserve those operands while adding the approved borrowed heading records. SourceSnapshots has five actual production constructors. Its new optional inventory stays unavailable outside the approved actual body source frame. Existing source scanner consumers and the bounded F389 terminal observer remain unchanged except their declared F390 composition.

Initial writer scope is comparison.rs and its existing libtests only. F378's current document.rs test image remains frozen. Root must explicitly release the document.rs production-query lease before F390 writes that file, and revision.rs changes follow the approved separate nonterminal observer contract. No new API, generic, module, file, copied donor stack, source role or budget is selected by this factual update. The fresh claim uses a dedicated worktree and target, with one sequential Rust lane shared with other workers.


### Q-S961-INT-1138, F390 baseline test module placement

Register this S96.1 test setup finding under F-X390. INT adopts the independent worker report .claude/reviews/F-X390-baseline-compile-pass-1.md, SHA5f8c49fd92a23a470464b9fa06d022ba4f44f0c7d48902605564f0f983e63a94. Actual Root baseline28467 ended after one directly waited LIB child with exit101. The appended helpers and three tests sit inside the freestanding issue446_compaction_uses_source_space_ranges_and_segments function at comparison.rs:50810, rather than the existing tests module which ends at50400. Five fixture lookup errors and three inner-test warnings follow. Every catalogue, body and public case Result remains unvisited. This supplies no semantic RED. The earlier clean preparation report remains immutable with its incorrect module-location assumption explicitly corrected by this actual review.

Move the complete new test block into the existing test module before its actual closing brace. Preserve every prior source byte, existing test, fixture, assertion, selected case and shipping prefix. Do not expose the private fixture, add a module or suppress the warning. Freeze this correction with Q1139, obtain independent affected review and rerun only the invalidated seven-command baseline on the same dedicated worker target with a fresh result directory. Reuse compiled dependencies only in that same tree, without borrowing an executable or relabeling the failed attempt. No product repair is authorized before actual baseline classification.

### Q-S961-INT-1139, F390 digest evidence formatting

Register the second test setup finding from that same independently assessed attempt under F-X390. comparison.rs:51070 and51071 format the sha2 digest Array using unsupported LowerHex, producing the other two actual compiler errors. Use the existing byte-wise two-digit lowercase hexadecimal conversion already present in comparison.rs. Preserve the same complete input bytes, SHA256 algorithm and intended evidence values. Add no hashing dependency, public API, output waiver or changed test expectation. Freeze and qualify with Q1138, retaining exact failed diagnostics, all unvisited cases and every local/final obligation.


### Q-S961-INT-1141, F390 same-name fixture crosses the wrong admission domain

Register this S96.1 test/contract fixture finding under F-X390. INT adopts independent worker .claude/reviews/F-X390-baseline-runtime-pass-1.md, SHA349e6ce8f378165d64f27707ec8784057a024f36cccc7fab3d3e093ad5c4240d, two test/contract defects and zero smells or nitpicks. Actual6627 completes all seven children on unchanged product7c with sixteen qualified main boundary refusals, sixteen full neighbor controls and72 already accepted cardinality cases. The same-name case at comparison.rs:50848 instead returns Ok, then fails its first receiver-byte assertion at50893. Its intended Err assertion and resolutions are unvisited.

Unchanged Keep separates two changed ranges. Existing range-local complete carriage at26035 accepts each independently. The approved whole-story name exclusion applies only to new admission outside an already accepted range, so it cannot globally narrow this existing successful route. Retain this exact successful input as characterization and qualify its complete pending membership, both literal destinations, save/reopen and real second comparisons. Add a separate real new-domain name collision beside its required changed hyperlink neighbor, with the opposite name outside the selected pair and actual source/alignment premises. It must decline the new route and keep the old Result. Preserve all identity obligations, existing range priority and old guards. Do not strip/rename markers or claim Word safety from old Ok.

### Q-S961-INT-1142, F390 marked-move negative lacks a selected marked move

Register the second fixture finding from that same actual review under F-X390. The stable fixture at comparison.rs:50865 swaps one unmarked Keep owner with the bookmarked Stable owner and actually returns Ok. Existing delete-first alignment at25253 may keep Stable matched and send unmarked Keep through pair_moves at896. That does not reach the marked owner guard at13513. The receiver-byte assertion fails before the intended refusal checks, so this is not a broken guard or qualified refused-operation atomicity.

Keep the original successful input and qualify its complete public lifecycle independently. Add a distinct negative where the unique marked owner crosses two distinct retained unmarked owners, prove the actual unchanged alignment and unmatched equal marked signature before expecting the existing refusal, then preserve full immediate-input atomicity. Do not broaden the move guard, change delete-first alignment or force an otherwise supported comparison to refuse. Freeze only affected tests and the bounded plan clarification for different-agent review. Qualify the changed body on old production before any product repair, reusing the source-identical sixteen-neighbor and72-case evidence with explicit applicability. Keep all original main REDs and pending mechanisms, new-domain exclusions and final gates.


### Q-S961-INT-1145, F390 indexed-cell dispatch needs positive admission

Register this S96.1 source/contract finding under F-X390. INT adopts independent worker .claude/reviews/F-X390-product-source-preflight-pass-1.md, SHA821ac3f3bd354003071a948ce6b57b7d694c48f8afb7795aab63eb0a772ae480, two defects and zero smells or nitpicks. comparison.rs:22076-22104 selects a fallible aligned cell path from marker emptiness alone. cell_paragraph_alignment can return Some with zero actual HeadingBoundaryPairs at21461, so noneligible indexed cells can enter a different emitter or surface different first errors. No executed changed cell result is claimed.

Require actual admitted heading records before selecting the new indexed-cell route. Preserve the separately qualified F389 terminal route, complete-Field priority and exact old provider/error path for noneligible inputs. Do not catch a failed mandatory publisher and retry. Add finite same-count cell controls for no admitted record, including an old complete-field carry consuming a candidate and an unsupported marker transition with a competing later error, beside the genuine new positive. Establish the new discriminators on the actual pre-repair source before claiming RED, then qualify the correction. Source1 and its passed production type check remain their original epochs.

### Q-S961-INT-1146, F390 retained run children need existing qualification

Register the second source finding under F-X390. comparison.rs:25796-25802 rejects every non-root raw run child before the existing source-qualified publisher, contradicting the approved retained unknown run payload contract. complete_run_selection at14535-14558 and preserve_run_source at14854 already supply concrete ordinal/physical-source selection and preservation. No runtime data loss or successful raw-child comparison is inferred.

Defer supported ordinary run payload to those existing qualification paths. Keep actual fields, comments, revisions, unsupported boundary content and significant gaps excluded. Do not delete raw bytes, broadly admit arbitrary XML or add new Source authority. Add a qualified non-root run-child positive and inverse with literal spelling/scope, both saved/reopened destinations and real second comparison, plus relevant unsupported twins. Prove the old blanket decline on the actual pre-repair source before product correction. Preserve all earlier main RED, neighbor/cardinality/identity controls and every unperformed full gate.


### Q-S961-INT-1147, F390 new tests need explicit parent item scope

Register this S96.1 test compilation finding under F-X390. INT adopts independent worker .claude/reviews/F-X390-native5-compile-pass-1.md, SHA6eaa07b741e55b26850640aa869802f9b9b6ed13c7bf29ac3a972c818a6dcec3. Actual98919 ends after one directly waited LIB101. Its64 unresolved-name/type errors belong to newly added test/helper scopes, while the production-only check passed. The new items are normal test-module members, so this is separate from the corrected inner-item placement. Both catalogues and both bodies remain unvisited, with no semantic RED.

Add only the necessary local parent/module imports and explicit qualification of private types in new helper signatures. Keep all production, original baseline and existing test bytes, predicates, fixtures and selectors unchanged. Do not broaden public visibility or module-wide old name lookup to bypass the error. Freeze the scope-only correction and exact plan rebind for independent affected review, then rerun only the still-unperformed five-command pre-repair discriminator batch on this same worker target with fresh results and a new actual artifact. Preserve all failed diagnostics. Additional type or ownership errors, if any, require their actual compile evidence. Q1145 and Q1146 product repairs remain unperformed until their discriminators actually qualify.


### Q-S961-INT-1148, F390 competing error needs an actual refusal premise

Register this S96.1 fixture finding under F-X390. INT adopts independent .claude/reviews/F-X390-Q1145-Q1146-native6-runtime-pass-1.md, SHA0360334cb44a9965df3a2164bf33965a54bd4df8a7381c616b5ef50e6dbdf873. Actual56203 directly waits LIB0, two catalogues0 and cellBODY101. The zero-record complete-field case proves Q1145 RED and the genuinely admitted partner passes. The second negative case assumes NUMPAGES to PAGE must refuse, but its actual old publisher supports whole-field replacement and returns Ok. Its current cell Result is unvisited. This is a fixture defect, not permission to narrow supported field changes.

Preserve all actual results and the controller fatal. First run only the unvisited raw-child body with a reviewed retained-artifact extension, without rebuild or replay. Separately qualify a finite real later paragraph refusal before using it to distinguish first-error routing. Keep real source/model admission, the unsupported first owner, actual old indexed Results and strict per-case failure ledger. No fake error, forced guard, Source substitution or claimed outcome for an unvisited consumer. Re-review the corrected fixture and affected actual runtime before product closure. Remove the residual new unused parent import under existing Q1147 scope cleanup. Q1145 and Q1146 product repairs remain pending their qualified tests-first evidence.


### Q-S961-INT-1152, F390 successful partial resolution needs complete survivor checks

Register this S96.1 test-contract finding under F-X390. INT adopts independent .claude/reviews/F-X390-working-microscope-pass-1.md, SHAbb79567fced46c5f1cc0e4b5c305cd877d76d4787bc11fa147d07cacdec48211. At comparison.rs:52462-52473 the successful partial-ID branch checks count, length decrement, retained id900 and selected-id absence, but not the promised complete surviving revision snapshot or literal held owner state. Separate full-author destination copies do not certify these partial copies. This is a source-supported missing discriminator, not observed product corruption or universal partial-resolution support.

Strengthen successful partial copies with exact surviving revision membership and unchanged unselected kind/text/owner facts, plus literal held-owner content and mark predicates appropriate to the selected actual revision. Keep existing refusal full atomicity and all supported/refused branch distinctions. Do not weaken the contract to a count-only assertion. Independently review the affected test and run its actual deciding body after the frozen current epoch and classification end. Preserve current BODY9 pass as its original weaker epoch, not closure of this finding. All other scoped, mutation and final gates remain pending.


### Q-S961-INT-1153, F390 held inventory fixture needs existing modeled placement

Register this S96.1 fixture finding under F-X390. INT adopts independent .claude/reviews/F-X390-fixed-native7-runtime-pass-1.md, SHAf603eb73840f0107821699b0ab2b4a325b4c10dfca97c09e13a725ecbd470571. Actual BODY6 completes six collision refusals, then comparison.rs:51878-51885 assumes a top-level body del containing p is modeled. The existing story grammar makes that ancestor opaque, so the actual inventory is empty and the held public cases remain unvisited.

Use an actual existing modeled held owner and prove placement/source before public collision assertions. Keep the opaque placement as an exclusion control. Do not widen product grammar or claim unvisited held/alias/raw cases passed. Requalify only the affected body and preserve all actual completed observations and failed premises.

### Q-S961-INT-1154, F390 projection oracle must allow valid text segmentation

Register this S96.1 oracle finding under F-X390. The same independent actual review records BODY7 first VML/body/gain publication, projection maps, negative controls and Reject lifecycle before Accept's assertion at comparison.rs:52198 rejects Look plus space against Look-with-space. The helper at51654 records physical text leaves although Word comparison legitimately splits them. The remaining seven combinations are unvisited.

Keep per-owner literal text, paragraph/envelope boundaries, properties, marker/source facts and exact retained leaf maps. Allow legitimate text/run segmentation only within its corresponding qualified owner. Never flatten different owners together or substitute observed output for expected input. Requalify both destinations, actual second comparisons and all eight original combinations.

### Q-S961-INT-1155, F390 related graphs need disjoint authored bookmark fixtures

Register this S96.1 fixture finding under F-X390. The same independent review cites comparison.rs:52536-52572 copying bookmark id77 and name Related into body, header and footer. BODY11's first gain/Run comparison reaches the existing duplicate-authored-id guard at document.rs:7295-7307 and fails before graph or destination assertions. All six positive comparisons remain unqualified.

Keep the original duplicate guard and failed observation. Construct independently asserted disjoint authored bookmark ids and names per story while retaining the same-spelled relationship id with distinct actual owning targets. Preserve both directions, all three granularities and both independent destinations. Do not waive identity validation or infer graph preservation from the current refusal. Requalify only this affected body.


### Q-S961-INT-1156, F390 strengthened partial test needs its existing enum scope

Register this S96.1 test compilation finding under F-X390. Actual Root3111 strict scoped Clippy exits101 before complete lint qualification. Four E0433 diagnostics at comparison.rs:52618 and52623 name RevisionKind in the new Q1152 partial-selector test without a local import. Actual diagnostics, checked child receipt and234 exact source guards are retained in .claude/scratch/F-X390-scoped-clippy1-20261127. No new native artifact or semantic result follows.

Add only the existing crate RevisionKind import inside that actual test. Keep production, fixtures, survivor/held-owner predicates, scope and visibility unchanged. Preserve the failed epoch and unrun native8 preparation. Freeze a new source/plan epoch for independent affected review, then rerun strict Clippy before final controller rebind or actual affected bodies. Further actual diagnostics remain required work, not waived lint.

### Q-S961-INT-1157, F390 related fixture query must borrow actual XML bytes

Register this S96.1 test compilation finding under F-X390. The same Root3111 compile reports E0308 at comparison.rs:52848. The existing comparison_bookmark_keys signature at document.rs:23809 requires a byte slice, while the new per-story fixture assertion passes a UTF-8 string slice. This is a test call type mismatch, not product identity refusal or a runtime observation.

Pass xml.as_bytes() from that same actual package-derived UTF-8 string. Do not clone, serialize, alter XML, relax the existing query or weaken independent per-story identity assertions. Keep every other source and predicate exact. Include this narrow correction in the same independently reviewed source freeze and renewed strict compile/lint before rebinding the still-unrun15-command batch.


### Q-S961-INT-1158, F390 refusal assertions must pass strict lint

Register this S96.1 test lint finding under F-X390. Actual Root46786 renewed strict scoped Clippy reaches linting after the type corrections and exits101 for two err_expect diagnostics at comparison.rs:53216 and53239. Raw logs, checked receipt and234 exact source guards are retained in .claude/scratch/F-X390-scoped-clippy2-20261127. These are test assertion style failures, not semantic test execution.

Replace only those two Result<String> err().expect chains with expect_err, keeping existing refusal messages, error equality, fixtures and all other assertions unchanged. No warning suppression or product change. Freeze the minimal source/plan correction for independent affected review, rerun strict Clippy and only then rebind the unchanged15-command protocol to its final actual source. Preserve both failed strict epochs and the unrun native8 preparation.


### Q-S961-INT-1159, F390 controller must separate source rows and case expectations

Register this S96.1 controller finding under F-X390. INT adopts independent .claude/reviews/F-X390-native9-controller-pass-1.md, SHAf687d274ff0fcba1e35289b80bf434c5f8ca8b571a44afb057fc926d9056b84b. Actual Root38505 records nine checked children0: LIB, seven exact catalogues and BODY1 with ten completed placements. The wrapper fails1 because RUNNER.py:279 overwrites the main source-row variable from105, later read by guard155 as dictionaries. The next BODY2 PRE guard raises the actual tuple-index TypeError. Final source qualification also fails on that overwritten variable. No Rust product failure or unvisited body result is implied.

Give source rows a separate single-assignment name, isolated from all four case-expectation assignments. Preserve all actual failed-wrapper truth. Prepare a reviewed retained-artifact extension for only the eligible unvisited bodies, no LIB/catalogue/BODY1 replay. Leave any independently identified invalid held fixture pending its own Q1153 repair rather than rerunning a known false premise. Requalify current234source/config/environment/membership and the saved last actual successful child artifact identity before executable access, with fresh runtime/fixture output and direct waited receipts. Keep the worker plan/source frozen during continuation, acknowledging this canonical process amendment in ignored progress. Later coverage remains an explicit union of actual epochs, not a relabeled15-child success.


### F390 held fixture follow-up under Q-S961-INT-1153

INT adopts independent .claude/reviews/F-X390-mutants-contract-pass-1.md, SHA534536d9465f5cf6a19d038c9c5b1d991e733605e8b91b848cbf08bde44bbb55. The retained Q1153 invariant is still unqualified: the revised recipe at comparison.rs:51931 places markers directly under paragraph-local del, while document.rs:15175 permits only its existing modeled child set there. A held revision snapshot or package read does not qualify marker placement for that inventory. This is the same unsupported-fixture fault, not a new product grammar defect.

Preserve both opaque recipes as exclusions where appropriate. Prepare a real existing modeled held owner, prove actual typed placement and inventory/public premises, and require ordinary GREEN before the deleted-view mutation. Never widen grammar, forge Source or infer a kill from this known bad premise. Keep the current worker code frozen while five other unvisited bodies run on their already compiled artifact. Only then apply the qualified held-fixture repair and run its affected existing body on a new library artifact, without replaying unchanged bodies.

### Q-S961-INT-1160, F390 previous-owner mutation needs a reached terminal discriminator

Register this S96.1 mutation qualification finding under F-X390. The same independent review cites OPERATORS.json:81 choosing the nonterminal properties/held body for the previous_mark_position rposition-to-position fault. That body's unchanged Tail avoids terminal marking. Comparison.rs:12811,12843,12972,13007 and15293 own the actual final-owner calls and selection. No variant has run, and no kill or product defect is claimed.

Keep the same single product operator and bind an existing terminal multiple-owner case, with exact ordinary source/behavior applicability and its intended owner/mark/destination assertion. Existing cardinality controls are a concrete candidate. If actual mutation survives or is masked, preserve that result. Do not add another fault or fabricate a failure in an unvisited branch. Reconcile the finite unique-control set and controller count before independent final review and execution.


### Q-S961-INT-1161, Root must gate metadata commits on successful prose checks

Register this S96.1 orchestration finding under F-X390. Root's new Q1160 text copied a prose semicolon into the four canonical records. The actual prose check returned1, but the separately scheduled dependent commit still ran as574d3f75. This is a Root metadata execution defect, not a product change.

Replace the prohibited punctuation in all four copies and require an actual successful prose result before the follow-up commit. Preserve the failed check and original commit without history rewrite. Gate dependent tool calls explicitly on the returned child exit status. A successful outer orchestration script does not make a failed child check pass.


### Q-S961-INT-1162, F390 DrawingML projection acceptance frontier needs causal diagnosis

Register this S96.1 acceptance finding under F-X390. INT adopts independent .claude/reviews/F-X390-native9-unvisited5-runtime-pass-1.md, SHA68369ea5d6aea45d19d41c516833943283427b6ccbf45711f7f73611910da3b8. Actual Root82955 completes four other bodies and all four VML projection variants. The first normally read DrawingML/body/gain case reaches one projection event, then returns the real body-item0 acceptance error before its destination assertions. The ordinary anchored producer has one docPr9 and no identified grammar/duplicate-ID fixture flaw. Actual normalized signatures and candidate XML are absent, so isolated product-versus-fixture causation remains unproven.

Run a separately reviewed bounded retained-artifact diagnostic for this failed projection test with the existing cfg-test RDOCX_POLICY_DIAGNOSTICS presence flag. Capture actual global_guards accepted/edited/rejected/original signatures and candidate main/model data from comparison.rs:129-137 and1662. Keep inputs, source, compilation artifact and all acceptance/refusal checks unchanged. Record this distinct diagnostic configuration and failed outcome, not a GREEN or performance sample. Diagnose the real mismatch before repair, retain supported existing DrawingML behavior and do not relax the postcondition or invent an ID/shell explanation. Then select only affected remediation and source-bound regressions. All earlier passed observations retain their exact scope.


### F390 Q-S961-INT-1162 causal disposition and bounded analysis correction

INT adopts actual diagnostic review8bcc43ee and causal proposal0211fea8. Complete accepted/edited signatures differ only by one99-character declaration-only namespace binding tuple in CT_Anchor.source_namespace_bindings. Rejected and original remain exactly equal. The current drawing reader conservatively captures prefix bytes from namespace declarations, while drawing_signature retains that provenance after discarding raw XML in its private analysis copy. No authored geometry, docPr, shell or Source mismatch is the observed cause.

Normalize only this analysis-copy provenance before raw XML is discarded. A unique nondefault binding may be omitted only when actual retained raw establishes that its prefix occurs solely in namespace declaration attributes. Keep all nondeclaration lexical and decoded dependencies, including unknown values, text, comments, PI and entity spellings. Retain defaults, duplicate binding order, missing or unparseable raw and every uncertain case. No hardcoded prefix or URI, vocabulary-only QName filter, reader/model/source/output mutation or guard-wide binding removal is permitted.

Implement within existing comparison.rs and its test module, without a public API, new module or general visitor framework. Reuse existing concrete event handling and unchanged admission limits. Account for every added borrowed-raw scan, prefix/token comparison and temporary decoded allocation as real analysis work. Do not add a Source constructor, credit, role, allowance or read-limit retry, clone a whole story, or claim a new global work/peak bound. If existing primitives cannot qualify this finite optional proof, retain provenance and report the exact gap. Final resource/timing riders remain mandatory.

Use the actual failed DrawingML case as RED. Add normal-reader declaration-only equality and meaningful used-name/opaque-value/text/PI/entity/default/duplicate/missing/malformed partners, plus original model immutability. Rerun all eight projection combinations and the actual affected existing drawing signature/format/custody controls, not an unrelated full suite. Combine the independently clean held-fixture proposal in one coherent source freeze, qualify its own actual inventory/public controls and preserve all old failed epochs. Independent source review, strict scoped checks and meaningful mutations remain required before preparation.


### Q-S961-INT-1163, Newly tracked reviews must be included before prose validation

Register this S96.1 metadata finding under F-X390. Independent mutation review pass2 identified a prose semicolon in the already committed diagnostic protocol review at .claude/reviews/F-X390-Q1162-diagnostic1-protocol-pass-1.md:13. Root had checked prose before staging that new file, so the tracked-file scanner did not include it. Its original c809b0ad content and source-independent verdict remain preserved in history.

Correct only the punctuation, stage every completed new review record before the prose gate, and commit only after the gate passes on the actual included files. Preserve the original diagnostic provenance and do not relabel semantic findings, code or execution. This extends Q1161's actual-exit gating discipline to the gate's complete changed-file membership. No product check is repeated for this punctuation-only correction.


### Q-S961-INT-1164, F390 optional analysis byte iterator must compile unambiguously

Register this S96.1 compilation finding under F-X390. Actual Root80611 strict scoped Clippy exits101 for one E0282 at comparison.rs:3545, reported in both lib and lib-test builds. The new depth-zero Text-event whitespace check uses text.as_ref().iter(), leaving the slice AsRef target ambiguous. Checked logs and234 exact guards are retained in .claude/scratch/F-X390-scoped-clippy4-20261127. No repaired native result or complete lint pass is claimed.

Use the actual byte iterator directly through the existing BytesText slice dereference, or an equally narrow explicit byte type. Preserve the whitespace predicate, proof conservatism and every other normalizer/source/test byte. Freeze the one-expression correction with exact inverse and independent affected review, then rerun strict Clippy before final affected-native preparation. Retain the failed compilation as its original epoch. Reconcile later canonical metadata-only Q1163 alongside this appendix without changing the approved analysis contract.


### Q-S961-INT-1165, F390 analysis text guard must pass strict match lint

Register this S96.1 lint finding under F-X390. Actual scoped Clippy5 exits101 with one collapsible_match warning promoted to error at comparison.rs:3544 to3547. The Q1164 byte iterator now compiles, but its nested whitespace condition belongs in the existing match guard. The actual receipt records234 exact source guards and retains the failed epoch in .claude/scratch/F-X390-scoped-clippy5-20261127.

Combine depth==0 and the unchanged negative ASCII-whitespace predicate in the Text-event guard, returning None in the same branch. Preserve all remaining source, conservative proof behavior and actual stored models. Freeze an exact inverse, obtain independent affected review and rerun strict Clippy before the seven affected native selectors. Do not suppress the lint or claim repaired runtime outcomes from this source-only correction.


### Q-S961-INT-1166, F390 namespace dependency fixture must bind prefixes before reading

Register this S96.1 fixture finding under F-X390. Actual native10 BODY1 exits101 at comparison.rs:37974 because the used-name partner contains scopeOnly:proof before that prefix is bound. The new test closure calls issue425_anchored_policy_fixture at35300, which immediately reads its package, before the closure replaces the root namespace declaration at35305. The four existing drawing controls pass. This setup failure does not establish a signature-policy defect or qualify the seven new dependency partners.

Construct the normal fixture package with its tested payload and actual inherited namespace binding before the first read of that payload. Preserve the strict ordinary reader, meaningful differing bindings, all seven dependency partners, defaults, uncertainty, duplicate ordering and model immutability. Do not weaken namespace validation or change an inherited-dependency case into a locally shadowed constant. Independently review the correction and rerun the affected ordinary test.


### Q-S961-INT-1167, F390 repeated DrawingML comparison must preserve bookmark identity

Register this S96.1 runtime finding under F-X390. Native10 BODY6 reaches the first DrawingML/body/gain comparison with Ok and one projection event, after all four VML combinations pass. The current destination then passes resolution, save/reopen, zero-revision and literal-destination assertions before the second comparison fails at comparison.rs:52600 with duplicate bookmark id77 in authored XML. That shared loop has no direction ledger, so its failing Accept or Reject direction is not established. The remaining DrawingML combinations are unvisited. The unique error originates at document.rs:7295 during a staged reopen at33357, not the initial duplicate-input check.

Diagnose the actual failing direction and staged candidate before prescribing a rewrite. Retain source, candidate XML and identifier counts at the existing refusal using bounded test-only diagnostics when existing evidence cannot distinguish the cause. Preserve the actual Result, ordinary publication and duplicate guard. Repair only the demonstrated source, staging or provenance invariant, with a different discriminating partner where applicable. Keep both resolved destinations, exact projection maps, second comparisons and all eight combinations mandatory. No duplicate exemption, identity renumbering, dropped marker, hidden retry or reduced lifecycle assertion is authorized.


### Q-S961-INT-1168, F390 source alias positive must reach its supported lifecycle

Register this S96.1 runtime finding under F-X390. Native10 BODY7 passes the real modeled deleted DrawingML inventory premises and eight atomic collision refusals, then the source-alias positive comparison fails at comparison.rs:52020 with a paragraph-boundary refusal. Its source at52315 uses a WordprocessingML namespace alias, entity-spelled id77, explicit empty marker envelopes and preserved opaque marker attributes. The six raw refusal partners are unvisited. This is a distinct supported positive frontier, not proof that the collision guard caused all eight refusals.

Trace the first actual alias admission or publication mismatch against the approved QName, decoded identity and physical-source contract. Preserve original authored marker bytes and opaque attributes, actual owner/source correlation and every negative guard. Correct the demonstrated narrow cause without replacing the alias fixture with canonical prefixes, stripping its opaque metadata or treating an unsupported recipe as successful. Independently review and rerun the alias lifecycle, actual inventory cases and six raw refusal partners. Preserve the native10 failures and their exact source epoch.


### Q-S961-INT-1169, F390 alias diagnostics must recognize an unprojected source owner

Register this S96.1 diagnostic protocol finding under F-X390. Independent native11 review finds .claude/scratch/F-X390-native11-diagnostic-prep-20261127/RUNNER.py:133 selects alias observations only when a typed marker name equals Alias. Q1168 is investigating whether that very typed projection or source qualification failed. The source diagnostic schema also permits the actual captured marker or source bytes. A real raw alias owner could therefore be recorded with its actual decline while the wrapper incorrectly rejects the capture as missing.

Recognize this finite alias case from its actual captured or raw source operand when the typed alias marker is unavailable, then join the immediately following decline by the same actual test and position. Preserve every typed field and raw event, without inventing a case label or treating absence as a successful projection. Keep source26 frozen, preserve the first sealed preparation and publish an independently reviewed exact runner correction before execution. This is protocol metadata only, with no new product or ordinary GREEN credit.


### Q-S961-INT-1170, INT must restart completed agents for assigned follow-up work

Register this S96.1 orchestration finding under F-X390. Root sent Q1169 remediation and its later status requests with send_message after the author had completed its preparation turn. That API delivers a message but does not start a completed agent. Root confirmed the completed state through interrupt_agent and preserved the observation in .claude/scratch/S96.1-F390-Q1169-idle-dispatch-20261127.json. The diagnostic source and original sealed preparation remained intact and no runtime occurred during the idle interval.

Use followup_task when assigning work to a completed agent, including the independent reviewer. Reserve send_message for coordination with an already running agent. Root has restarted both actual roles with the finite correction and review tasks. Preserve their original ended reports and source leases, then require actual successor END and independent review before execution. No additional product check or ordinary outcome is claimed for this orchestration correction.


### Q-S961-INT-1171, F390 passive marker snapshot must compile as a JSON expression

Register this S96.1 diagnostic compilation finding under F-X390. Actual native11 owned75595 exits1 after its sole LIB child exits101 with234 exact source guards. Compiler JSON reports no rules expected dot at crates/rdocx/src/comparison.rs:25914: the markers snapshot gives serde_json an array followed by map without grouping it as one expression. All six catalogues and bodies are unvisited. No new namespace outcome, repeated-comparison operand or alias cause was observed.

Parenthesize the complete existing array-map expression inside the JSON value. Preserve actual operands, tuple order, evaluation, presence gating and every other snapshot and product byte. Freeze an exact inverse and independently assess the correction. Rebind the established seven-command diagnostic runner to the corrected source and a fresh result directory without changing its semantics or redoing its framework. Retain this failed compiler epoch and require actual fresh compilation before any body. No stale executable fallback or ordinary GREEN credit is permitted.


### Q-S961-INT-1172, F390 staged diagnostic snapshot must precede package consumption

Register this S96.1 diagnostic compilation finding under F-X390. Actual native12 owned32794 exits1 after its sole LIB child exits101 with234 exact source guards. Compiler JSON reports E0382 at crates/rdocx/src/document.rs:33376: the passive staged-main snapshot borrows self.package after the unchanged reread call at33346 consumes that field. The earlier JSON grouping expression now compiles. All six catalogues and bodies remain unvisited, with no semantic diagnostic observations.

Capture only the required owned actual staged-main XML snapshot under cfg(test) and the existing diagnostic presence gate before the existing package-consuming branch. Use that snapshot at the actual later refusal. Preserve the existing reread, source/provenance operands, actual Result and error propagation. Do not clone the package, introduce an alternate read, or allocate this diagnostic snapshot on the ordinary path. Freeze the exact narrow correction and independently assess it, then minimally rebind the same seven commands to fresh evidence and require a successful current compiler before bodies. Preserve both earlier failed compilation epochs without stale artifact or ordinary GREEN credit.


### Q-S961-INT-1173, Both bookmark scanners must validate complete marker context

Register this shared S96.1 product finding under F-X390. The independent native13 Q1168 cause assessment confirms the actual Alias attempt reaches gate05 with valid typed markers and missing edited inventory. In crates/rdocx/src/document.rs:23894, comparison_bookmark_keys creates a new reader from the closing suffix of an explicitly empty paired marker. The locked reader rejects that unmatched closing tag before its intended End check. The accepted-view bookmark_marker_spans scanner at23763 has the same context defect. The hidden internal Err is established from the exact source and pinned reader behavior, rather than claimed as an independently printed runtime message.

Use each already bounded complete actual marker slice, consume its actual opening Start on the same strict reader and then require the immediate matching End. Preserve the outer namespace and modeled-owner admission, actual ID/name decoding, accepted-view visibility versus full tracked inventory, pairing, uniqueness, physical source ranges and child/content refusals. Do not allow unmatched end tags, rewrite the alias fixture, discard opaque attributes or change None into an empty inventory. Apply the same rule to both actual scanners. Add focused controls in existing test modules for self-closing versus explicit-empty markers, alias/entity spelling and preserved opaque attributes, plus child/text/comment/PI/CDATA and malformed-close refusals. No new file, module, API or Source entitlement is authorized.

#### Adopted native13 causal disposition for Q1167 and Q1168

INT adopts ended independent reports b5b7cce0 and e3aef63a. Q1167 is the actual Accept repeat: the two projected publications differ only in the corresponding wp:docPr id value10 versus9, then exact byte comparison triggers a whole DrawingML deletion/insertion with two physical bookmark77 copies. The duplicate guard is correct. Q1168 is the complete-marker reader context defect above. Native13 capture completion and namespace diagnostic0 are distinct from the two failed product bodies and ordinary acceptance.

For Q1167 retain the exact-byte fast path. A further no-op proof is limited to the existing source-qualified projected typed DrawingML pair and its uniquely corresponding actual direct wp:docPr under the real w:r/w:drawing/wp:anchor-or-inline path. Validate the actual namespace, unqualified id attribute, decoded numeric value, single occurrence and malformed/duplicate cases with existing concrete primitives. Map any closed-fragment parser coordinates back to actual publication bytes with checked arithmetic and exact unchanged body proof. Only the two actual id value spans may differ. Require byte equality everywhere else, including quote delimiters, opaque attributes, geometry, relationships, marker payload, namespace declarations and ordering. Retain the original owned publication on that proved no-op. Ambiguous, multiple, foreign or opaque paths keep the prior route, with any required positive that cannot qualify reported as a gap.

This permits no whole-model equality substitute, generic XML normalization, arbitrary id masking, duplicate exemption, marker renumbering, hidden retry or new Source constructor, role, credit or allowance. Account for actual extra namespace closure, scans, ranges, decoded values and comparisons without claiming a global bound. Add a distinct qualified ID-only control and genuine geometry, payload and opaque-attribute negative partners. Preserve all eight projection combinations, both saved/reopened destinations and their real second comparisons, original drawing identity/custody controls, Alias lifecycle and six raw refusals. Independently review the actual repairs, run a scoped all-targets compiler iteration before sealing if needed, then strict ordinary qualification and the existing meaningful mutation campaign.


### Q-S961-INT-1174, Projected identity scanner must release its namespace borrow

Register this S96.1 implementation compilation finding under F-X390. Actual scoped CHECK child17168 exits101 with234 exact source/configuration/membership guards. Both lib and lib-test report the same E0502 at crates/rdocx/src/comparison.rs:27875: the new qualified identity scanner reads buffer_position while the returned namespace still borrows its reader until the existing owned namespace conversion at27883. Conditional strict Clippy was correctly left unrun after the failed prerequisite.

Move the after-event buffer position read into the actual Start or Empty branch, immediately after the existing namespace-to-owned-string conversion releases that borrow. That offset is used only in this branch. Preserve the exact event position, namespace conversion, qualification predicates and all other behavior, without another reader call or namespace allocation. Retain the failed iteration and rerun the scoped all-targets compiler check before its conditional strict lint. Final source freeze, independent microscope and real ordinary regressions remain mandatory.


### Q-S961-INT-1175, Source handover must distinguish contract and HLD role counts

Register this S96.1 handover metadata finding under F-X390. The sealed Q1173 repair-source1 HANDOVER.md:3 labels CONTRACT-PINS as13 and calls the five HLD roles overlapping. Its actual JSON contains221 source/build rows, eight contract rows and five disjoint HLD rows, totaling234 unique roles. Root authenticated all72 bare-list manifest payloads and every actual current row. The source guard counts and successful compiler/lint evidence are correct.

Use the actual eight-plus-five disjoint role interpretation, recorded in .claude/scratch/F-X390-Q1175-source-role-correction-20261127.json. Preserve the original sealed packet and manifest as historical evidence. The correction is external metadata, with no worker source, frozen plan1174, test, compiler or predicate change. Native14 and the independent microscope consume the correct actual JSON and this explicit correction. Reconcile canonical1175 at integration without repeating unaffected product checks or claiming an execution at a new metadata SHA.


### Q-S961-INT-1176, Bookmark postcondition must compare namespace context provenance

Register this remaining S96.1 product finding under F-X390. Independent actual cause report8865aea7 authenticates the retained-artifact diagnostic: accepted and edited signatures differ only by two necessary71-byte z namespace declarations on moved bookmark markers, while rejected exactly equals original. revision.rs:4231 and3000 correctly preserve namespace meaning during paragraph merging. comparison.rs:27572 currently treats those closure bytes as raw content, causing the final acceptance failure at1713. Keep the actual output declarations, scanner fixes and complete acceptance/rejection guards.

INT approves the following bounded contract amendment after independent contract pass1 reports zero defects, zero smells and zero nitpicks, SHA65d680a0d66eceb6e3f1086937ed85f49fcb0d8ffa03e6668b993b89d22ac17c. The selected explicit postcondition-analysis policy does not infer declaration origin from identical XML. On an actual source-qualified, child-free modeled Word bookmarkStart or bookmarkEnd, namespace declaration lexical spelling and placement are binding provenance regardless of producer. Compare the exact non-namespace envelope and complete actual effective prefix-to-URI frame. This deliberately includes producer-authored declarations in the analysis-only equivalence. It supplies no claim that a declaration was generated. Actual XML and every authored declaration remain literal in publication, with independent custody controls. Namespace URI meaning, opaque attributes/values, entity and quote spelling outside namespace declarations, root QName, marker identity, boundary and order remain deciding.

Use the existing raw_occurrence_representation primitive at comparison.rs:10495 for its actual root declaration projection and sorted complete bindings, only after strict physical qualification. Its output alone supplies no marker ownership. Add one substantive private helper with this concrete shape in existing comparison.rs:

```rust
fn project_postcondition_bookmark_sources(
    model: &CT_Document,
    snapshots: &SourceSnapshots,
    cleaned: &mut CT_Document,
) -> Result<()>;
```

Its sole production caller is the Postcondition arm of project_source_body, after the existing mandatory snapshots.body and empty-property source handling, immediately before postcondition_body. Alignment, generic push_boundary_tokens, public APIs and existing direct postcondition_body callers stay unchanged. Build an ordered ledger from actual paragraph pointer/source/root bindings and complete direct-child ranges. Match each actual Word marker to its modeled kind, decoded id/name, run boundary, raw_before and child-free state, plus its exact indexed extra_xml record and physical order. Account for the existing empty-property filter when mapping surviving indices. Equal strings, pointer identity without physical correspondence, id alone or a QName-only search are insufficient. Unsupported containers, fields or uncertain run mapping must retain their old literal representation without another Field/source construction.

Each qualified ledger entry supplies paragraph ordinal, surviving raw slot and the exact envelope/frame identity. Replace only that payload in the existing cleaned analysis copy with an unambiguous NUL-prefixed internal signature key and length-safe serialization. This is non-XML signature material, not Source or output. No parser, renderer, writer, publication or Source operation may receive that key. The remaining postcondition_body, normalized_body_with_options and token/signature paths must be verified as string/property-only consumers before implementation. Drop the cleaned copy after its signature is produced. Preserve the original model and package. Reuse the existing shallow cleaned clone, detach only actually changed paragraphs and account for their real payload/key/ledger copies. No extra whole-story clone, second resolution, TLS, registry, trait, generic, file or module is selected.

Default declarations or resets, duplicate or ambiguous attributes/bindings, missing context, unknown prefix, malformed/child-content roots or uncertain occurrence mapping receive no new equivalence certificate and remain literal. Any required positive that cannot qualify is a reported gap, never a safe-skip success. Qualified frame comparison must retain every actual binding needed by opaque values rather than use a vocabulary-only QName scan. Mandatory existing source/read errors retain their priority, and genuine checked allocation/backend refusal cannot become a semantic skip. No new Source, receipt, role, credit, allowance or quota is granted. Count actual snapshot/child/namespace scans, decoded values, closure buffers, range records, serialization and paragraph detach work without claiming a global bound.

Local discrimination must prove the actual inherited-versus-local Alias closure case, intentional origin-neutral authored declaration spellings and placement, source/model/output immutability, alignment identity and internal-key confinement. Namespace URI, opaque attribute/value, non-namespace entity/quote spelling, marker id/name/order/run boundary and QName changes must remain distinguishable. Default/reset, duplicate, unknown, malformed, child and uncorrelated cases retain literal behavior. Preserve literal authored declaration custody through public destinations, save/reopen and repeats, along with both full postconditions and the six raw refusals. Review source applicability before choosing affected replays, retaining native14's nine earned GREEN bodies and two scanner RED/GREEN pairs. Strict local checks, independent microscope, actual ordinary Alias completion, meaningful mutations, integration and all final riders remain due. Independent contract closure has now passed. INT authorizes the bounded implementation and focused checks, while actual source, runtime, mutation, integration and final acceptance remain pending.


### Q-S961-INT-1177, Bookmark census must use the existing XML error conversion

Register this S96.1 implementation compilation finding under F-X390. Actual Q1176 scoped CHECK child78809 exits101 with234 exact source/configuration/membership guards. Lib and lib-test report the same E0425 at crates/rdocx/src/comparison.rs:10380 because the new census references a nonexistent xml_error helper. No further compiler finding is reported and conditional strict Clippy remains unrun.

Use the existing local style mapping the actual parser error to Error::Other through its to_string value. Preserve the actual Result, mandatory preparation/error order, optional recognition policy and every source/context predicate. Add no error type, retry, reader call or exception shortcut. Retain the failed compiler epoch and rerun the scoped all-targets check before its conditional strict lint. This resolves compilation only, with final independent microscope and affected ordinary execution still required.


### Q-S961-INT-1178, Bookmark census result should name its concrete record collection

Register this S96.1 strict lint finding under F-X390. Actual CHECK2 child81014 passes with234 exact guards and no warnings. The subsequent strict Clippy child82033 exits101 with the same exact guards for one type_complexity finding at crates/rdocx/src/comparison.rs:10350. The nested paragraph_records function spells its concrete record vector inside Result and Option. No runtime test is performed by these compiler checks.

Name that existing concrete Vec of raw-slot index and signature bytes with a local MarkerRecords type alias inside project_postcondition_bookmark_sources, and use the alias in the nested return type. Preserve the exact tuple layout, collection, ownership, Result and predicates. Add no wrapper, trait, generic, public API or lint suppression. Retain the failed strict epoch and rerun strict all-targets/all-features Clippy on the corrected source. The prior all-targets CHECK remains its actual successful source epoch, while the strict retry supplies current compilation. Source microscope and affected ordinary outcomes remain pending.


### Q-S961-INT-1179, Bookmark key observer must inspect the actual analysis bytes

Register this static S96.1 test-oracle finding under F-X390. The new namespace matrix at crates/rdocx/src/comparison.rs:35858 searches a debug-formatted signature for the literal internal-key prefix, while raw Vec bytes are formatted numerically. That positive expectation cannot observe an actually produced key. The corresponding fallback string search at35926 can pass vacuously. The local projection result is assembled at35771. No runtime outcome has been observed for this candidate.

Inspect actual cleaned extra_xml byte payloads after the one real helper invocation, using the actual NUL-prefixed key bytes. Return this passive presence fact alongside the existing projection results. Require real key presence in the qualified baseline and real absence in fallback controls. Preserve original source/model/output immutability and all semantic equality/inequality assertions. Do not replay a helper, parser or Source operation just to observe it, change product qualification or claim a test pass from this static correction. Final strict compilation, independent microscope and actual matrix execution remain required.


### Q-S961-INT-1180, Complete the promised bookmark qualification refusal controls

Register this static S96.1 coverage finding under F-X390. The new matrix at crates/rdocx/src/comparison.rs:35770 covers qualified namespace equivalence, deciding non-namespace and URI changes, default/reset/child exclusions, actual key presence and confinement. Its source author identifies the still-missing explicit duplicate namespace or expanded-attribute, unknown or unbound prefix, malformed, uncorrelated-slot and repeated-original-pointer controls promised by Q1176. Compiler and strict lint success do not supply these semantic observations. The candidate remains deliberately unsealed.

Complete those focused controls in the existing test module before source handoff. Begin with real valid source/model/snapshot setup where possible. Any private contradictory capture or model mutation is a negative proof test, never public input admission or Source authority. Verify no new equivalence key and original-data immutability, or the existing mandatory preparation error priority where that is the actual intended boundary. Do not weaken qualification or claim coverage from code branches alone. Run the exact new matrix once with current source/artifact/catalogue and direct waited-body evidence, then final strict compilation and independent microscope. A passing applicable observation is consumed by the later scoped gate without replay. Report any new actual product failure before remediation outside this tests-only correction.


### Q-S961-INT-1181, Bookmark qualification must reject duplicate expanded attribute names

Register this actual S96.1 qualification defect under F-X390. The Q1180 matrix runs a successful current LIB and exact catalogue, then the body exits101 with234 exact source/artifact guards. After its earlier positive, deciding-negative and fallback cases pass, the normal-package duplicate-expanded-attribute case is admitted by the reader and receives a new analysis key. The failure at crates/rdocx/src/comparison.rs:36027 shows the qualifier at10384 checks only lexical attribute names, allowing two different prefixes for the same namespace and local attribute name. Later negative cases are unvisited. No matrix GREEN or conditional strict result is claimed.

Keep the input reader and actual output policy unchanged. Within the bounded optional paragraph qualification, retain the existing lexical/default checks and resolve actual non-namespace attribute names through the real scoped namespace reader. Track resolved namespace plus local name, using the correct no-default-namespace rule for unprefixed attributes, and decline the ambiguous paragraph on a duplicate expanded name or unknown prefix. Namespace declaration checks remain separate. No id, value, source byte, model tuple or declaration is rewritten. Preserve all existing census and physical ownership predicates. Account for the additional bounded namespace/attribute pass and its real storage, without a new Source, role, credit, allowance or Field read.

Retain the exact failed source and all three actual receipts. The existing new matrix case is the discriminator and must not be weakened. Run its fresh LIB/catalogue/body successor, preserving actual reached and unvisited facts. Only after all three succeed may final strict lint and independent source review proceed. Report a different actual failure before further remediation. Ordinary Alias lifecycle, raw refusals, meaningful mutations, integration and final gates remain pending.


### Q-S961-INT-1182, Bookmark qualification must account for normalized namespace identity

Register this S96.1 defect under F-X390 from independent microscope pass5, SHA2699a038fce964171407c2a6af437520e87a05b7c44e0f180d73919c90799438. At crates/rdocx/src/comparison.rs:10433 the new duplicate expanded-name set copies raw Bound namespace bytes. Pinned quick-xml0.41.0 name.rs:339 and365 explicitly describe non-normalized Namespace values, with raw declaration copying at692 and708 to726. Thus xmlns:x='urn:F390' and xmlns:y='urn:F39&#48;' can evade the set for x:proof and y:proof despite denoting the same expanded name. The later normalized tree scope does not repair this preceding qualification. This is a supported source finding, not an executed new partner. Actual Matrix2 and strict Clippy remain successful at their exact source epoch.

Adopt the independent recommendation to conservatively decline the optional new certificate when any actual inherited namespace binding or local declaration in the bounded qualified paragraph requires entity expansion or normalization-sensitive value handling. Cover the complete context, not only marker-local declarations. Keep ordinary reader admission, mandatory errors, actual source/model/output, default/reset/duplicate/unknown handling, non-namespace bytes and all previous qualification predicates unchanged. Add no Source, Field read, public API, module, quota or output normalization. Count actual checks as real work. Preserve ordinary supported Alias positives and literal authored declarations.

Add the exact equivalent-URI duplicate partner and a genuinely source-qualified inherited-context partner in the existing matrix, retaining prior assertions. Run the fresh focused LIB/catalogue/body once on corrected source and final strict lint only after success. Preserve earlier observations and failed epochs. Then repeat the independent affected microscope and bind the remaining three consumer tests to the corrected artifact. Meaningful mutations, current-provider integration reconciliation and final gates remain pending. INT authorizes this bounded remediation without a separate user question.


### Q-S961-INT-1183, Qualify the Alias repeat failure after its first comparison succeeds

Register this observed S96.1 lifecycle failure under F-X390. Native15 actual manifest260c79ccdef4d79da54dbe0403fb0d15199fcfd66e2b845d55f411d0b5ccd269 binds six started/waited children with exact234 source/configuration/artifact guards. Three catalogues pass. Projection and styled/partial bodies pass completely. Inventory BODY1 exits101 at crates/rdocx/src/comparison.rs:53077 when the actual reopened destination compares against its independent baseline, returning duplicate bookmark id77 in authored XML. Its initial Alias comparison now succeeds and the current resolution, save/reopen and literal destination assertions precede this failure. Direction and selector are unlogged. Six later raw refusals remain unvisited. Independent runtime reportd01423c6 confirms this frontier without inventing a duplication cause.

Preserve duplicate identity and full destination guards, original Alias input and all actual successful observations. Before selecting a product repair, perform one separately reviewed retained-artifact diagnostic BODY on the same qualified source and executable, with the existing presence-gated diagnostics explicitly enabled. No LIB, catalogue, source change or rebuild is required. Capture actual duplicate-guard source/candidate counts, staged/reopened XML and preceding physical heading operands when reached. Existing hooks do not record this helper's direction or selector, so disclose that absence and do not infer loop progress. The actual Rust101 remains failure even if a diagnostic capture wrapper succeeds. Do not require later global guards that the failure prevents reaching.

An independent actual-cause assessment must establish the physical duplication and its publishing branch before any product amendment. Do not renumber markers, remove opaque metadata, waive duplicates, relax postconditions or change the valid fixture. Actual source qualification, prospective repair review, Alias/raw6 completion, meaningful mutations, current-provider integration reconciliation and final sprint gates remain pending. INT authorizes this bounded diagnostic and adopts the recommendation without a separate user question.


#### Q1183 actual cause and bounded no-op contract

Independent actual cause reportab8ccfed6ff025c5f8f8316b88c7787958fc4ab545c27e48a559aad91bb8abdd authenticates diagnostic2 manifestcd5e6ca0/26. Its actual middle owner at stderr5756 has identical typed model facts except two raw marker namespace declarations. Actual alignment retains corresponding owner1/1. compare_paragraph:16332 and paragraph_boundaries_differ:19634 select whole deletion plus insertion. The staged1749-byte candidate contains two physical bookmark77 starts, while actual parsed provenance775-byte XML has one. The duplicate guard correctly enforces its default single-instance allowance. Direction and selector remain unobserved. INT adopts this cause and the bounded repair direction, with independent contract closure required before source edits.

Add a private fallible source-qualified no-op in existing comparison.rs, immediately after compare_paragraph's existing no-op and before its whole-boundary replacement. Preserve the current generic alignment signatures, coalesced boolean, boundary predicate, public APIs, output renderer and duplicate/postcondition guards. Require leaf_capture false, a supplied original_source, matching nonempty complete typed bookmark arrays, and actual unique original and edited owners in the SAME current mandatory source frame. No marker or observer context means immediate old-path fallback before new fallible work. Restrict this additional no-op to runs containing only ordinary RunContent::Text, with zero-run paragraphs allowed. Drawings, Fields, breaks, tabs and other content retain their old path before new proof work. The actual Alias paragraph has only ordinary text. This does not change the shared postcondition qualifier or claim broader closure equivalence. Missing, ambiguous, stale, reused, unproved result-owner or unsupported context gains no no-op. Do not search an older frame to borrow authority.

Extract the existing substantive paragraph_records qualification into one private common function returning the concrete optional ordered raw-slot/key records. The existing postcondition projector and new paragraph no-op are its two real consumers. Preserve complete original/captured source agreement, Word paragraph/child qualification, run spans, exact raw slots, complete modeled kind/id/name/boundary/order, non-namespace lexical envelope, effective namespace frame, and every default/reset/duplicate/normalization-sensitive/unknown/child/field refusal. The postcondition projector keeps its existing whole-model repeated-pointer census and filtered-slot mapping. Common analysis keys remain private non-XML signature material and never reach a parser, renderer, writer, real model, package or publication.

Actual source frame maps can overwrite repeated paragraph pointers, so pointer presence alone does not establish unique occurrence. Add one private sparse ambiguous-paragraph-key set to SourceSnapshots. Populate it passively during the EXISTING mandatory paragraph capture when its key was already captured in that same frame, before overwriting the old row. Do not add a source reader, resolution, Field preparation, Source constructor or allowance. The new no-op declines if either key is ambiguous. This may conservatively decline cross-input shared pointers and must not change ordinary capture, mandatory error order or any existing publisher. Count the extra existing-map query and sparse set storage as actual work. No reverse content search or equality-based identity recovery is permitted.

For a qualified pair, require the passed original_source to equal the actual closed original paragraph captured in that current frame. Make exactly two local paragraph analysis copies, substitute ONLY their proven marker raw slots with their exact envelope/frame keys, and require FULL CT_P equality rather than an equality helper that omits root attributes or other fields. Preserve every other modeled property, run, raw payload, root-attribute record and ordering fact. Before residual comparison, explicitly require every original and edited run to have its genuine RunSource entry in that SAME current frame, owned by that exact actual run pointer with its actual captured paragraph/run context. SourceMetadata may omit absent entries, so equal empty facts alone never qualify. Conservatively exclude shared-root or unproved outer Field/result contexts using the existing frame records. Require actual owner_paths for both paragraph pointers and reject any path containing the existing cached-result role7, including a simple outer Field result with empty result_origins, result_ancestors and unproved maps. Missing path or unsupported owner domain remains literal. Add this actual role7 negative rather than treating absence of inner Fields as outer-owner proof. This additional gate belongs only to the new no-op, since postcondition properties-only frames legitimately omit plain-run records. Separately build SourceMetadata::paragraph residual facts on the ORIGINAL paragraph pointers using that SAME frame and current options, requiring equal complete facts and no fields. This retains actual paragraph-root, run-root and typed-content source facts. No copied paragraph pointer supplies Source authority. If either original source or its physical run/root context cannot be qualified, retain the old decision or its existing genuine checked error. Do not normalize arbitrary XML to force equality.

On success return only the exact supplied original_source.to_owned(), as the existing no-op does. Allocate no revisions and invoke no replacement or extra publication. Keep actual namespace declarations, marker bytes and opaque metadata literal. The two paragraph copies and keys are analysis only and are dropped. Actual work includes the two complete qualification scans, namespace/closure/range records, source residual scans, two paragraph payload copies, key copies and full equality. No whole-story/body clone, per-paragraph global bound, cache, registry, trait, generic, file, module, new Source role, credit or quota is selected.

Preserve the genuine prior ordinary Alias repeat failure as old-source RED without another old binary build. Add a focused existing-module regression for the qualified no-op and its false-positive partners using real mandatory captured source where possible. Require valid closure-only equality, exact original publication and no new revisions, plus deciding real text, formatting, non-namespace opaque attribute/value, entity/quote, root/run source metadata, marker identity/order/boundary/QName and namespace URI changes. Missing/wrong/ambiguous source, repeated pointers, unsupported Field/result owners, normalization-sensitive/default/duplicate/unknown contexts and leaf capture must retain their original path. Private contradictory negatives remain private and supply no public admission or Source authority. Preserve all earlier matrix assertions and original first-error priority.

After independent contract closure, implement this bounded amendment and current HLD03/04/12 intent. Run one shared current LIB with exact catalogues/bodies for the namespace matrix, new no-op regression, full inventory/Alias/raw6, projection and properties/partial consumers, with final strict lint only after successful bodies. Batch compilation once and preserve each actual result. Shared compare_paragraph consumers earn the projection and properties rechecks, while unchanged direct drawing/scanner observations retain only proven original applicability. Then independent affected microscope to zero defects, smells and nitpicks. All eight meaningful compiled mutations, canonical F359field18db reconciliation, scoped preparation/integration and final sprint gates remain due. No product implementation is authorized until the independent contract review closes this amendment.

Independent Q1183 contract pass1 now reports zero defects, zero smells and zero nitpicks, SHA7b57d119d482ff9ec81374dafaa81fab2d6d92b81f9ca762c21a522c993628b4. INT has read and adopts that exact closure assessment. The bounded implementation and finite local qualification above are now authorized. Actual implemented source, consumer success, independent implementation microscope, mutations, integration and final acceptance remain pending.


### Q-S961-INT-1184, Use an actual marker-preserving cached Field fixture

Register this S96.1 test-premise finding under F-X390. The Q1183 finite batch manifest10666751f850dc56915aac3493b81b5e0039d0dccef223980316c1016cdc29e1 binds eleven directly waited children with exact234 source/configuration/artifact guards. LIB and five catalogues pass. Namespace, full inventory/Alias/raw6, projection and styled/partial bodies pass. New no-op BODY2 passes its earlier37 probes and real public no-op/save-reopen/repeat checks, then exits101 at comparison.rs:36214 because its fldSimple cached-result model has no bookmarks. The intended role7/common-qualifier checks are unvisited. Strict lint is unrun. No product defect or role7 test pass follows from this failed premise.

The existing prepared_field_result_owner fallback at comparison.rs:25380 retains physical runs when cached_result_owner_projection returns None. Lower text.rs:6919 deliberately returns None without ordered_result. Preserve that provider and all product decisions. Replace only the unsupported test recipe with the real non-nested complex PAGE begin/instruction/separate/result/end form demonstrated by fx349_hyperlink_child_origins_rebase_independent_parent_and_revision_axes at text.rs:32711. Its child cached result retains an actual bookmark pair through cached_result_owner_projection at32731 and32739, with no nested cached Fields of its own. Preserve the actual Alias marker bytes and all intended no-inner-field, genuine provider-role7, run/source, common-qualifier-positive and no-op-refusal assertions. Derive the result through the same actual mandatory capture and provider handoff, never insert modeled markers or a role tag as substitute authority.

Retain the entire failed source and actual receipts. This is tests-only fixture correction under the unchanged independently approved no-op contract, with no reader, Source, output, eligibility or product predicate change. The complex donor is source-supported, not a claimed runtime result. Compile the successor once and run its exact catalogue and affected no-op body, then strict lint only after success. Other actual successful bodies may be consumed with explicit production/test-helper applicability because their inputs and functions remain unchanged. Independent full affected implementation microscope, all eight meaningful mutations, field18db integration reconciliation and final gates remain due. INT adopts this bounded correction without a user question.


### Q-S961-INT-1187, Select the actual paragraph owner before building the cached-result fixture

Register this S96.1 test-source finding under F-X390. The Q1184 successor has actual LIB12813 and catalogue13030 success, followed by BODY13060 exit101 with exact234 source/configuration/artifact guards. Immutable native manifestc7cd7de68cfb7c626135cfd7dfb315f45c79d53699e9bc38884714195111320f preserves all32 payloads. At comparison.rs:36158, direct_element_spans on a paragraph supplies its first child bookmark, which is then passed to the checked p-inner helper. The helper correctly rejects the different owner name before any complex Field is constructed. Complex-form, cache-owner and role7 assertions remain unvisited. Earlier37 probes and public no-op/reopen/repeat assertions still pass. Strict lint remains unrun.

Independent runtime reportac7557706f3a86aaeaeff53cee1b191498b2df754e27d9f59ac87857e11fcaa3 confirms the child-versus-root contract at direct_element_spans:3154 and element_inner_range_any_prefix:3322. Reassess this fixture's complete source/root/context invariant rather than guessing another index. Use the ALREADY normally read baseline's actual main XML, main_body_source range/bindings and story_content_spans to select its complete first actual Word paragraph. Verify the expected Alias owner and actual Word namespace, close that actual source against its inherited bindings, and retain its paragraph_shell opening/closing and effective prefix context. Extract only its proved actual inner bytes for the complex PAGE cached result. Ensure the inserted w Field controls resolve to the real Word namespace. Preserve every Alias byte and the original marker/cache/provider/common-qualifier/role7 assertions. No new baseline Document read, model-marker insertion, provider change or Source authority is selected.

Preserve Source15 and all actual failed epochs. This remains a tests-only correction, with no product, HLD or unrelated test change. Have a different independent reviewer check the complete owner-selection and context recipe before its next three-command successor. Then fresh LIB, exact catalogue and affected body, conditional strict only after success. Retain the four earlier complete successful bodies by exact product/other-helper applicability. Full implementation microscope7, meaningful mutations, field18db union and final gates remain due. INT adopts this bounded correction without a user question.


### Q-S961-INT-1189, Express the cached-result fixture iteration without indexed range lint

Register this S96.1 strict test lint under F-X390. Q1187 actual LIB33273, catalogue33432 and BODY33442 all pass with exact234 source/configuration/artifact guards, including actual complex/cache-owner/marker/common-qualifier/provider-role7 refusal assertions. The subsequent strict Clippy child34124 exits101 solely for needless_range_loop at comparison.rs:36198, where role0/1 indexes the two documents. Strict manifest83c583f22071b2877fab3b77ab431cdfdf2dec6b05297223ad45f1a969521645 preserves the failed lint. The real affected body is successful, not relabeled by the later lint failure.

Change only that test loop to docs.iter().enumerate(), retaining actual0/1 order and the identical borrowed Document for each existing source access. Replace only docs[role] references within that loop with the corresponding borrowed document. Preserve every provider/source/role assignment, predicate, no-op observation and product/HLD byte. Add no clone, reader, model change or lint allowance. Retain the complete successful runtime and failed strict epoch. Run the fresh scoped LIB/catalogue/affected body and conditional strict successor to bind the final current executable and source, without replaying unrelated successful bodies. Full implementation microscope7, meaningful mutations, field18db union and final sprint gates remain pending. INT adopts this mechanical tests-only correction without a user question.


### Q-S961-INT-1191, Correct the final mutation operator applicability statement

Register this S96.1 controller metadata finding under F-X390. Independent controller3 reviewdbad10d16811a099210b8c343e80ca4c458b1075cf544abae14cef62cf1a9087 authenticates all53 members, eight exact current variants/inverses and the complete finite37 protocol. OPERATORS.json:103 still says M06 has sixteen exact current kernel slices. Actual independently joined data proves fifteen exact slices plus a separately inspected diagnostic-only heading_boundary_pair delta, with explicit new no-op/common-qualifier applicability. The runner contains no stale sixteen-exact assertion, and no additional execution, fault or restoration gap was found.

Preserve the ended controller3 and publish a separately sealed metadata-only controller4 successor. Correct that single M06 limits statement to the actual fifteen exact slices, disabled diagnostic-only delta and current no-op/Root applicability requirements. Preserve the exact runner, eight faults/selectors, full variants/inverses, source/configuration bindings, historical72 limits and all finite37 actual-wait/restoration/classification requirements. Clearly label the metadata succession without rewriting the old packet. No target access, source mutation, compiler or body is authorized by this preparation. A different independent assessment of the correction and Root's separate execution grant remain required. INT adopts this bounded correction without a user question.

## Current local qualification checkpoint

Complete current Source71 binds comparison66f5, Documentbd87, revision092 and worker field9535. Independent full implementation microscope7 reports0defects/0smells/0nitpicks, and all final product bytes remain unchanged through preparation. Current Q1189 LIB/CAT/no-op body and strict48896 pass. Four earlier complete affected bodies retain exact production/outside-test/helper applicability, without a false single fresh five-body claim. Original failed compiler, fixture, observer, namespace, lifecycle and lint epochs remain immutable.

Mutation runtime3 manifest9c41811e6e798c76f926a7b53aec70141a1ae5a18f4ecc450217e475ac1a05be supplies37 directly waited and guarded children, eight exact restorations and five final restored controls. Independent report86b7cada4edae0f31bb87ec82b92c61626ee8c7639652d02045daa801990fe5e qualifies all eight sensitivities. M04 proves the required source error disappears, without a printed admitted-pair payload. M08 proves an earlier real positive publication Result fails, without claiming later map assertions were reached. Final restored cardinality completes72/72 and projection completes all8 combinations. The final restored artifact is716e1c7ed5746d8d1addbdcb6f333952638238a9be1733d40643b803efd62d43, not the earlier b65 artifact.

This checkpoint records local implementation evidence only. The plan stays approved and the feature stays in-progress. Source/namespace/model/output custody and the approved five HLD impact files remain exact. Root must preserve canonical F359field18db and newer Document/provider changes during integration, then run the minimal earned integrated checks. Source-built installed Python3.9/3.12, actual CLI, strict typing/stubtest, all13union, independent native/schema/Word16.115,49hashes/seven samples, original resource ratios and F286 NativeAll/PythonAll/RSS/timing, applicable WASM/publish/size/rustdoc, hosted CI, three-host SemVer/F321, full verification, sprint review and final completion ledgers remain pending.


## Integrated local checkpoint

Integration c2e221d9 preserves comparison66f5, Documentbd87, revision092 and canonical F359field18db. Independent integration microscope002fe687 reports zero defects, smells and nitpicks. The actual integrated build, three selected regressions and all-targets/all-features strict Clippy pass, sealed by runtime manifest4aa235952a16ea6561fbc5d92dffbf2fe30c4e547fa01ae33fa343f56d0a778e. The source-built worker qualification above remains its historical epoch. Durable delivery custody manifest1a5160d339aa54b4adbb89fe6df8a6cffcf572effe678bbef93bc0bf90426ea4 preserves all37 worker evidence directories, progress and consumed handoff.

F390 is integrated as reviewed, with its plan approved and delivery status in-progress. All named final public, installed, native, Word, schema, resource, hash, CI, SemVer, full verification, sprint review and delivery-ledger obligations remain pending. This checkpoint grants no provider completion or final acceptance.
