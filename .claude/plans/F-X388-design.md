# F-X388, Compare paragraph count and alignment changes inside table cells

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

This is the approved sole design contract after actual independent full contract pass1. Implementation, claims and execution remain pending. The source baseline is the integrated product at Root's recorded 4ebdf0e4, unchanged in metadata commit df1f0d45 which registers Q-S961-INT-193. Source pins accompany this preparation. Earlier readiness packets are supporting research, not competing plans. Shared rows are approved and unclaimed. The global draft gate still blocks new implementation claims.

## Problem

`crates/rdocx/src/comparison.rs:19392` compares physical cell children by index. Its guard at :19403 refuses differing child counts before comparison and :19457 refuses incompatible indexed child kinds. It cannot express the retained-cell paragraph insertion, deletion, merge and split inputs in issue453case1. This is a source fact. The reporter's historical failure and the contributor's claimed successes are not current runtime observations.

Preserving source occurrence metadata also requires the real paired-textbox projection. `comparison.rs:24298` resolves temporary revisions with Accept and Ids plus actual leaf ranges. `revision.rs:2792` currently refuses paragraph merging whenever any leaf observer is active. Final deletion followed by that projection therefore needs explicit transport through the existing renderer, as well as correct cell assembly offsets. No current fixture or RED has been executed for this design.

## Spec reference

- `docs/hld/03-architecture.md`, physical source owner, candidate transaction and mutation lifetime contracts. A model ordinal cannot substitute for the retained physical owner.
- `docs/hld/04-opc-and-packaging.md`, unmodelled XML preservation, namespace frames, relationship identity and package transaction contracts.
- `docs/hld/10-bindings-spec.md:3276-3315`, comparison diagnostics, existing revision preservation and package postconditions, and :3538-3575, option defaults, public consumers and left-side ignored-value policy.
- `docs/hld/12-testing-strategy.md`, regression, round-trip, installed/native applicability and native producer qualification. Actual old-source and fixed-source results remain separate from final external evidence.
- `docs/hld/14-development-backlog.md:10449`, F-X388 and intake B01 B02 B03 B08 B09 B10 B15 B16. The test gate is regression and the formal dependency list is none.
- Preserved intake `.claude/scratch/S96.1-github-intake-20261117-1`, HANDOVER plus ADDENDUM1 and MANIFEST2. PR454 verified-head b2d894224884a174cae7e7727aac6e3bd5bdd4e4, increment b8ad0989, released base eb980e94c8ae1f8b42612f918482bc627e0141a0. Only decoded verified Git blobs are donor authority. Historical raw-media mismatch is not a current source oracle.

## Approach

### Dispatch and source admission

Keep `compare_cell_from_xml(original: &CT_Tc, edited: &CT_Tc, location: &str, metadata: &mut Metadata<'_>, diagnostics: &mut Vec<ComparisonDiagnostic>, original_xml: &str) -> Result<String>`. First choose the exact compatibility predicate: same content count AND pairwise identical CellContent enum kinds. For this predicate execute the existing indexed algorithm unchanged, including extra_xml equality, formatting diagnostics, source extraction, original first errors, equal-length leaf splicing, root restoration and output bytes. Never catch an indexed-path error and retry alignment. A same-kind paragraph boundary refusal belongs to the existing route and the separate F389/F390 work.

For the complement, inspect eligibility without publishing XML or mutating caller source. Declined alignment enters the original indexed/refusal path, preserving its error order. Do not run speculative child comparisons to decide eligibility. The admitted new domain is ordinary paragraph structural change with every table/control anchor paired in the same order and same kind. Both cells must already be valid supported physical cells with a retained final paragraph. Malformed zero-paragraph or ends-with-table cells are not repaired by inventing a paragraph.

Use actual source frames through Metadata::cell_source and paragraph_source at comparison.rs:12138/:12105, `cell_child_spans` :25201 and `source_child` :3769. Check direct qualified modeled spans are complete, monotonic, disjoint and consistent with each model kind on BOTH sides. Empty model extras do not establish source-gap safety. Keep the original cell root, tcPr, lexical attributes, namespace frame, row/grid context, neighboring cells, relationships and nested table ownership.

For new alignment, recognized root-attribute carrier tuples must agree exactly and all genuine nonroot cell extra_xml must be absent on both sides. Recognized does not mean arbitrary raw-prefix similarity. Require actual interior inter-child source intervals to contain ASCII whitespace only. Original prefix through tcPr and suffix before the cell close remain exact shell bytes, including their boundary comments/PIs. Emit each original interior whitespace slot once in original ordinal order with its paired/deleted original entry. Insertions receive no copied edited-side opaque gap. A meaningful interior comment, PI, CDATA, text or unknown element refuses atomically. Legacy indexed source gaps remain untouched by this new restriction. Inspect edited intervals too, so a parser-discarded edited event is not silently ignored.

### Lower root-attribute seam

Add exactly this method to the existing CT_Tc impl in `crates/rdocx-oxml/src/table.rs`:

`#[doc(hidden)] pub fn raw_is_root_attributes(position: usize, raw: &[u8]) -> bool`

Its expression is `position == ROOT_ATTRIBUTES_POSITION && is_root_attribute_record(raw)`, matching the current tc writer at table.rs:2783 and the existing owner-specific CT_Row method at :2924. The private sentinel is text.rs:370. The public doc-hidden prefix predicate at text.rs:974 alone is insufficient. Native comparison and the existing lower tc writer both use the CT_Tc method. Do not expose or duplicate usize::MAX in Native, borrow CT_Row's method for cells, or add a carrier validator/framework.

This is an additive public method on a published crate even though doc-hidden. It accepts any usize and borrowed bytes, returns a Boolean without mutation and makes no XML-validity promise. No new constructor, compare option, Python binding or CLI flag is added. Wrong-position same-prefix data remains genuine raw. Full ordered carrier tuples remain byte-equal before the new route is admitted, so recognized root metadata is preserved rather than stripped. Tests with a foreign prefixed QName use bytes such as `<x:rdocxRootAttributes/>`, which the current prefix predicate rejects. Do not claim that this unchanged prefix predicate becomes a strict QName or carrier validator: a raw byte prefix beginning `<rdocxRootAttributes` retains the current lower predicate result and all existing source-validity checks still apply.

### Alignment and publication

Reuse `align` :22245 and `pair_gaps_by_kind` :22466 with current option-aware paragraph/table/control signatures. Every nonparagraph anchor must be paired, in original order, to the same kind. No unmatched table/control and no crossing a nonparagraph barrier to repair a field. Reuse `replace_changed_paragraph_runs` :22552 and `refuse_uncarried_field_owners` :22718 for supported whole-run changes, complete field ownership and disjoint bookmark/comment identities. Do not copy the donor's broader Uncarried/shared-marker relaxation.

Matched paragraphs call existing compare_paragraph, tables compare_table, typed controls compare_control_from_xml. Unmatched paragraphs use existing inserted_paragraph/deleted_paragraph and the same final_paragraph, previous_mark_position and mark_previous_paragraph policy used by current owners. If a proposed matched paragraph pair still has differing boundaries after the existing supported whole-run/field analysis, decline the new domain before emission. Do not publish a multi-paragraph string as one matched owner to evade F389/F390's separate boundary contract.

A private cell emitter in comparison.rs stores final XML entries alongside their actual EmittedOwner and a parallel local Vec<LeafPublication> for each entry. Split off each child publisher's newly appended proofs immediately. Preserve proofs predating the cell's leaf_mark. No shared body/control refactor, new trait, generic, file, module, feature or cache is required. Local concrete helpers may separate the genuine admission, proof remapping and assembly work.

### Terminal marking and final byte offsets

LeafPublication.range at comparison.rs:13347 is an emitted byte interval, not a model position or equal-text match. Marking a previous paragraph at :14540 can insert pPr/rPr bytes and namespace declarations, so an offset captured before terminal mutation is insufficient.

The new cell-local proof-aware previous-marker helper selects exactly the existing previous_mark_position and preserves existing PropertySide and error policy. It calls the existing paragraph mark writer. For a nonempty affected local proof buffer, retain the old paragraph XML until the new XML exists. Compute each tail boundary immediately after direct pPr, or after the root opening when absent. Prove old and new complete tails are byte-equal, including wrappers, runs and close. Every affected range must be nonempty, in bounds and wholly within that unchanged old tail. Shift it by the checked difference of tail starts. Refuse an unproved overlap or overflow. No source-text search, equal-text occurrence substitution, clearing or synthetic proof is allowed. Empty/self-closing paths reuse existing writer checks without fabricated leaves.

Complete ALL previous/final paragraph mutations before concatenating. Prefix sums use final entry lengths, including original whitespace. Shift each entry's local ranges exactly once into the cell, then account once for actual root restoration using the existing checked shift_leaf_publications at :13393. Verify all resulting slices before handing them to the actual observer. Existing equal-length splice_leaf_publications :13411 is retained only for the indexed route.

### Private callables and renderer construction paths

Keep these helpers in their existing owner files. No new external API except CT_Tc's utility is proposed. A concrete implementation signature for cell-local mark transport is:

`fn mark_previous_cell_paragraph<'a>(output: &mut [(EmittedOwner<'a>, String)], leaves: &mut [Vec<LeafPublication>], kind: &str, bindings: &[(String, String)], metadata: &mut Metadata<'_>) -> Result<PropertySide<'a>>`

It performs the existing mark operation plus the checked source-tail proof above, and requires output/leaves lengths to agree before mutation. It is not a forwarding wrapper: it owns the actual occurrence remapping. For no eligible previous paragraph, call the same existing mark routine so the original adjacency error is preserved. Do not substitute a preceding table or ordinal neighbor for an actual paragraph.

The concrete new private preflight callable on XmlTree is:

`fn observed_cell_merge_chain(&self, parent: usize, child_slot: usize, state: &RenderState<'_>) -> Option<Vec<usize>>`

The returned vector contains the actual first paragraph through the retained terminating paragraph, in contiguous parent child order. None means preserve the original observer refusal. It reads existing tree/source facts and selected marker predicates only, with no rendering, state mutation, new revision selection or error replacement. It proves all stated scope, kind, parent, chain, grammar and gap restrictions before any descendant render. Recompute nothing from equal text or model ordinal. It must check all indices/ranges without panic. Returning a vector is bounded by that actual cell chain, not the entire document.

Keep render_merged_paragraphs' existing signature. Its admitted nonempty-observer branch records child-local shifts around actual render calls. Its empty-observer branch executes the original rendering statements and namespace/property selection without the new preflight or source-gap scan. The outer merge append branch selects the proven chain for an observer and the unchanged existing discovery loop for no observer. No new RenderState field, protocol flag or alternate authority is needed.

There are exactly two RenderState construction sites. The public document candidate resolver at revision.rs:608 initializes empty leaf_elements, leaf_ranges and leaf_updates. render_with_source_ranges at :1076 initializes selected elements and parallel None ranges, then renders the root and performs its existing root-prefix shift. The ordinary resolver :774 passes an empty list into this second site. The text-leaf observer :780 validates whole qualified t/delText elements before selecting them. The publication-root observer :835 uses the same second constructor with nontext roots and therefore MUST fail the new all-text eligibility check. Both construction paths keep their current scope, resolution, retirement preparation and discarded behavior. No whole-list shift is added at construction or root completion.

### Same-owner revision observer transport

The actual production consumer is paired textbox projection at comparison.rs:24253-24317, which calls resolve_story_xml_with_leaf_ranges with Resolution::Accept and RevisionScope::Ids. Ordinary resolution at revision.rs:774 supplies no leaves. Publication-root transport also shares RenderState, so a generic nonempty-observer bypass would admit unrelated F362/field roots and is prohibited.

At the existing paragraph merge refusal site, allow only a bounded positively proved leaf-observer case: Accept plus Ids, all observed elements actual qualified t/delText leaves under qualified runs, a contiguous chain of semantic qualified p siblings directly under the SAME semantic qualified tc, and an actual terminating paragraph whose selected mark is retained. No crossed table, retained-table removal, transparent/opaque intervening owner, or missing merge partner. Sibling intervals between chain paragraphs must be ASCII whitespace as well, so existing gap relocation cannot move independent source. Within each paragraph only inter-element intervals are subject to the gap check, not literal text inside qualified leaf elements. Source ancestry and semantic_element authority both apply, with modeled qualified tc and p owners and qualified run ownership of every observed t/delText. Parent must be the actual immediate tc, not merely some ancestor tc. Chain paragraphs must have at most one direct pPr in first position, and selected descendants continue through existing validations. Foreign QName lookalikes and qualified elements under opaque ancestors do not acquire authority. Reject, All/Author/DateRange/Id observers, nontext publication roots and other parent contexts retain the existing observer refusal at its original point. Preflight eligibility there without executing fallible descendant rendering, so unsupported cases retain that first error.

For the admitted observer chain, require paragraph-internal intervals outside element children to be ASCII whitespace only. Meaningful omitted comments/PIs/CDATA/text refuse rather than disappear. Preserve the existing ordinary empty-observer merge implementation and byte output exactly. The bounded observer uses the same actual current opening, retained last pPr, relocation namespaces, selected descendant validations and closing bytes as render_merged_paragraphs at revision.rs:3384. It changes only where actual rendered leaf ranges are recorded. Before each pPr/child render take leaf_updates.len(), render using the actual current namespace frame, then shift ONLY that newly updated suffix by the exact append offset in the merged paragraph. At the parent append take a separate mark and shift only that merge's updates by the actual parent output length after the existing sibling-gap writes. Removed leaves stay None, retained leaves keep their physical source ordinal. Outside-chain and earlier updates are not shifted again. The two new append shifts compose with the existing p/cell/ancestor opening and root-prefix shifts, each for its own coordinate frame only. At every append the mark is taken before rendering that child/chain and only leaf_updates[mark..] is moved. Do not apply the entire chain shift separately to each prior child after it has already been appended. Observe a later sibling outside the chain to catch accidental global shifts. Check offset arithmetic/range bounds in the new observer branch without changing the ordinary branch's execution.

Do not weaken the separate property replacement guard at revision.rs:2588-2595. It is reached only under Resolution::Reject, whereas the real paired projection is Accept/Ids. Public Reject has empty leaves, and direct observer Reject must retain its existing refusal. Both guards receive explicit controls. If the actual L02 fixture exposes another unsupported operation, retain the refusal and revise this contract through independent review. Do not silently broaden observer authority or drop L02.

### Existing public signatures and defaults

Native retains `Document::compare(&mut self, edited: &Document, author: &str, timestamp: &str) -> Result<Vec<ComparisonDiagnostic>>` and `compare_with_options(&mut self, edited: &Document, author: &str, timestamp: &str, options: &ComparisonOptions) -> Result<Vec<ComparisonDiagnostic>>`. Timestamp/options validation precedes staging as today. Accept/reject all take no public operand and return Result<usize>. Existing author, date-range and id selectors keep their arguments and matching semantics. Zero selected revisions returns the existing zero/no-op result without new markers.

Python retains `Document.compare(edited: Document, author: str, timestamp: str, *, granularity="run", ignore_formatting=False, ignore_whitespace=False, ignore_fields=False, ignore_comments=False, ignored_stories=None) -> tuple[ComparisonDiagnostic, ...]`. Granularity remains the existing run/word/character literal. ignored_stories remains a sequence of existing story-kind literals or None, with None and [] selecting the existing no-extra-ignore policy. This repair neither changes explicitly invalid None handling for required string/Boolean arguments nor introduces numeric coercion. `Document.revisions -> tuple[Revision, ...]`, `accept_all() -> int`, `reject_all() -> int`, the by_author(author: str), in_date_range(*, start: str, end: str) and revision_id(id: int) resolution methods remain unchanged. Binding failures retain their existing rdocx_to_pyerr mapping. Conservative publication occurs only for a changed staged package and retains its existing held-owner invalidation policy. Test held/fresh state on success and failure, rather than assuming reopen proves live-handle validity.

CLI retains its existing compare original/edited paths, author/timestamp/options/output and JSON policy, plus revision-list and accept/reject selection commands. No route-specific flag or hidden option is added. Native input/output comparisons, installed Python tuples and CLI result JSON are observed as their actual distinct public representations.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Physical cell alignment | compare_row :19314 and compare_control_content SdtContent::Cell :19975 call compare_cell_from_xml | Same retained cell source, namespace frame, typed control placement, no row.cells mutation | Compare candidate, diagnostics, literal tracked XML, both destinations, reopen |
| Public Native | Document::compare and compare_with_options at comparison.rs:1128/:1138 return Result<Vec<ComparisonDiagnostic>> | Existing defaults, staged original mutation, edited source untouched, no signature change | Before/after bytes and handles, save/reopen, repeat actual story_revisions |
| Revision destination | Native accept_all/reject_all at revision.rs:507/:512 return Result<usize>, existing author/date/id selectors | Existing selected revision policy, retained unselected owners, no observer for ordinary public calls | Resolution count/kind/author/id, literal per-owner destination and repeated resolution |
| Source occurrence restoration | Paired textbox compare at :24253, leaf observer :24298, restore_resolved_leaf_occurrences :13558 | Actual owner/ordinal/scalar/physical/domain/action proof, same-owner tc observer admission only | Nonempty ranges before mark, final slices, resolved map, restored metadata, later siblings |
| Python | Document.compare in rdocx-py/src/document.rs:15256, revisions getter :17312, accept/reject :17336 and published stubs _rdocx.pyi:1223/:1538 | Run default and existing false ignore defaults, explicit options, installed source-qualified wheel, existing held handle invalidation | Actual public call, tuple revisions, both saved/reopened destinations, strict typed use |
| CLI | commands.rs compare :1995, revision_list :1776 and resolve_revisions | Existing option parser and selection policy, no new flags | Same package and options, actual exit/result, both outputs and reopen |
| Lower classification | CT_Tc parser/writer and new raw_is_root_attributes | Sentinel AND bytes, exact carrier equality, actual lower source, additive utility only | Imported read, no-edit write, structural comparison, saved lexical preservation |

Python exposes the revisions tuple getter. Native story_revisions is not a Python method. Native-only tests cannot prove the installed Python/CLI routes. No collection getter, numeric conversion, measurement unit, new absence/default representation or new handle contract is introduced. Existing binding None/empty/default conversions remain unchanged and are tested through existing public options rather than a new conversion layer.

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Qualified tc | tcPr remains first, existing paragraph/table/control children retain legal order and final paragraph ownership | CT_Tc parser/writer table.rs:2433-2783, cell spans :25201 | A2/A4/A6, source-shaped XML and model assertions |
| Exact indexed route | Same count and same pairwise kind preserves successful bytes and late first errors, including genuine raw extras | comparison.rs:19392-19488 | A1, differential old/fixed result bytes and exact errors |
| New structural route | Only paragraphs unmatched, all nonparagraph anchors paired, valid final p retained | align/pair_gaps and actual cell source | A2/A4/A5 |
| Opaque/source gaps | Newdomain significant interior gaps refuse atomically, shell boundary bytes retained, legacy gaps unchanged | CT_Tc parser ignores nonmodel events, physical spans remain authority | A4 positive and negative gap controls |
| Terminal properties | Existing original/edited PropertySide rules, no lost pPr/rPr, final mark legal under both actions | mark_previous_paragraph :14540, final_paragraph :14646, revision :2792/:3384 | A2/A6/L01/L02 |
| Private observer | Exact leaf ranges after prefix and merge changes, restricted Accept/Ids same-tc chain, other guards retained | revision.rs:780/:2588/:2792/:3384, comparison.rs:24298/:13558 | A6/A7, nonempty actual leaves and refusal controls |
| Public publication | Error::Other through existing result, no source/relationship/model/owner mutation on refusal, original-side ignored values retained | compare_with_options staged transaction and HLD10 | A5/A8 |
| Root-attribute utility | Additive pub fn, Boolean conjunction, no new XML acceptance, no binding exposure | table.rs:2783/:2924, text.rs:370/:974 | A3, actual lower and upper users |

## Dependency readiness

Formal dependencies remain none. F293's reviewed empty-cell span/discardability contract and its integrated c4e99df1 source are preservation constraints, not permission to call unfinished capability Done. F375 Source9 row-cell-vector rebasing is in progress. This story edits cell CONTENT only and never row.cells, gridSpan, vMerge, omissions or F293 discardability, so no formal dependency is invented. Recheck these actual source contracts before claim.

D08-D11 remain F389 final union debt and D12-D13 F390 final union debt. Preserving these inputs does not mark those pending/unclaimed providers implemented or make them a hidden F388 local gate. The full 13-pair integration run waits for their reviewed implementations. If F388 implementation actually needs their behavior to pass D01-D07/R01/R02 or changes their owner contract, stop and revise dependency and source applicability explicitly before claiming it ready. No donor PR stack dependency is adopted.

## Genuine LOCAL provider gate

This bounded amendment is approved under Q-S961-INT-199 after actual independent review and INT adoption. The prior approved beforeimage is2979cedea158043a8ea05249fbae3f48509ecfed00a0e2460f58280b8c8b5b16, and the assessed private full-file proposal is610141bdf5774574a07800963cdc371093fe1a673fc93ad355efec16ea19a2fb. No provider implementation, execution, completion or global draft-gate exception is inferred. INT separately registers the genuine dependent F389 LOCAL edge after this contract adoption. F389 alone later extracts/reuses the implemented aligned emitter and adds its actual terminal witness handoff under Q198. This provider amendment introduces no unused product callback, parameter, public API or F389-specific source path.

The genuine LOCAL gate permits only the WORKFLOW dependency-prefix checkpoint after all of the following real provider work is complete:

1. Preserve every original local acceptance/test/mutant obligation in this plan. Execute actual source-qualified Native A1-A9, including exact legacy bytes/first errors, D01-D07/X01-X03/R01/R02 structural destinations, lower carrier classification, physical source gaps/raw/anchor/field/marker refusals, package/input/held atomicity and current options. Preserve the original A10 literal-input ownership and cross-story debt inventory and the local A11 physical owner/namespace/held-source controls. This is no waiver of any original local criterion.
2. L0 must reach the real paired consumer with NONEMPTY actual LeafPublication. L01/L02 must establish actual final-string/prefix offsets and restricted same-tc merge maps, including the mandatory final deletion, actual retained/removed source occurrences, later siblings and no cleared proofs. Keep all observer Reject/property/source/scope/nontext/boundary refusal controls. Empty or unreachable setup does not satisfy the gate.
3. Complete actual pending-save/reopen and both independent resolved-save/reopen destinations, then actual subsequent Native compare_with_options against their respective independently asserted policy baselines. Inspect actual story_revisions emptiness separately from diagnostics and repeat resolution. Preserve ignored values and original opaque authority according to the original plan. Bind results to actual old/fixed source, identified artifact/configuration and actual safe process waits.
4. Obtain meaningful source-qualified repaired GREEN, retained applicable old-source RED and the original discriminating compiled mutant results. Preserve setup/build/early-admission failures as such. Complete independent microscope passes until 0 defects, 0 smells and 0 nitpicks. No source review, diagnostic count, old unrelated probe or unexecuted oracle promise can substitute.
5. Implement ALL five named HLD impact files BEFORE local scoped verification, structured preparation and integrated dependency-prefix checkpoint: docs/hld/03-architecture.md, docs/hld/04-opc-and-packaging.md, docs/hld/10-bindings-spec.md, docs/hld/12-testing-strategy.md and docs/hld/14-development-backlog.md. Their changed current intent must match the provider implementation/source/source grammar and local evidence. This spec work is local delivery, not final oracle debt.
6. Pass the original exact /verify --scoped F-X388 floor with current source and all mandatory local metadata checks, without weakening any existing gate. Prepare the structured handoff with /complete-feature --prepare, actual source/build/wait evidence, independent clean review, implemented HLD list and explicit remaining final debt. Root validates and integrates the prepared source through the canonical workflow, records actual prefix evidence, and makes the integrated source an ancestor of any F389 claimed Base. A plan approval or review alone is not provider Done.

All original final qualification remains mandatory: installed Python3.9/3.12 and CLI, complete thirteen-pair union after F389/F390 readiness, independent native/schema/Word16.115, public API/SemVer/publish/rustdoc/size, applicable WASM, immutable49 harness/seven samples, final-source F286 NativeAll/PythonAll/RSS/timing and original numerical/resource/Field budgets, full verify and sprint review. Required final AS_BUILT/SPRINT_TRACKER and final plan completion ledgers wait for actual final acceptance and are written once by INT. The LOCAL exception changes that final ledger timing only, not HLD-before-verification or any unperformed qualification. Root's dependency registration and completion policy suite remain separate actual steps. No new baseline, oracle surrogate, source/target sharing, CI push or release authority follows.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Same-count same-kind cells, successful/raw/late-error controls | Exact old output bytes, diagnostics and first error, source unchanged on refusal | Native and existing indexed cell consumers | cell_alignment_legacy_dispatch | Final integrated stability/harness |
| A2 | D01-D07, X01-X03, exact R01/R02 | Literal tracked child order and legal final p, Accept gives edited and Reject original under existing ignore policy, neighboring cells/grid/relationships exact | Native direct/control/nested cells | cell_alignment_paragraph_changes | Installed/CLI and full union |
| A3 | Carrier true/wrong position/wrong bytes/foreign prefix/unequal lexical carrier | Both-part classification, no stripping or new raw admission | Lower writer and Native | cell_alignment_root_carriers | Additive API/package rider |
| A4 | Paired nested table/control, zero/one/many surrounding p, original/edited meaningful gaps and raw/wrapped owners | Only supported paragraph domain succeeds, table/control anchors and shell bytes retained, unsupported atomic refusal | Native direct and typed-control cells | cell_alignment_source_anchors | Schema and actual Word final debt |
| A5 | Fields/bookmarks/comments, ambiguous overlapping identities, complete/uncarried fields, later independent failure | Existing source-qualified guards and first errors, whole original/edited package and handles unchanged on refusal | Native compare + Python/CLI refusal | cell_alignment_refusal_atomicity | Same installed/public input |
| A6 | L0 then L01 final insertion and L02 final deletion with real nonempty source leaves | True consumer reached, exact ranges/slices/physical occurrence metadata after terminal prefixes and merge, no clearing | Real paired textbox and ordinary Native destinations | cell_alignment_leaf_transport | Source-qualified installed exercise and final qualification |
| A7 | Observer Reject/property replacement, All/Author/Id/DateRange, nontext roots, other parents, table crossing and significant gaps | Existing observer/property refusal retained, ordinary no-observer output unchanged | Private real renderer, public empty-observer path | cell_alignment_observer_boundaries | No broader capability claim |
| A8 | Omitted/default and explicit Run, Word, Character, relevant individual ignores and reporter combined mode | Existing defaults/ignored left bias, diagnostics informational only, original unchanged where no effective change | Native, Python compare, CLI | cell_alignment_options | Source-qualified installed 3.9/3.12 and CLI |
| A9 | Both destinations saved/reopened and compared again | Actual story_revisions empty on second comparison, no temporary revision leaks, correct resolution counts and selected/unselected retention | Native story_revisions, Python revisions tuple, CLI revision-list | cell_alignment_lifecycle | Same complete public package inputs |
| A10 | All thirteen exact donor inputs, each distinct | D01-D07 local result, D08-D13 retained separate cross-story results/debt, no omission or diagnostic-only success | Native and final installed union | cell_alignment_donor_union | F389/F390 readiness plus final union |
| A11 | Imported alias/default/foreign namespaces, held original/edited owners, properties and related-story cell contexts | Original physical owner and QName authority retained, no ordinal substitution, atomic failure | Native and installed supported stories | cell_alignment_owner_identity | Full scoped/source qualification |
| A12 | Final integrated sprint result | 49 unchanged baselines, seven samples, full verify, actual native Word/session, F286 resources and all applicable risk riders | Final integrated source/artifacts | Local results do not discharge | Mandatory final sprint gates |

### Literal intake matrix

Definitions below mean the exact closure bodies in the preserved verified donor function, not approximate prose fixtures. P(text) has xml:space=preserve. one=P("Open the window,"), two=P("then wait a while."), three=P("Close the door."), merged=P("Open the window."). in_cell wraps Lead., a two-cell table with changed first cell and unchanged second P("x"), then Tail. nested is the one-cell inner table with P("inner"). control(content) is the exact around-wrapped sdt/sdtContent closure. linked and heading retain the donor's exact local anchor/bookmark/Heading1 closures. The exact helper/body reference is the retained `F388-cell-alignment-readiness2/DONOR-FUNCTION-REFERENCE.rs.txt` and 13-pair JSON. Do not reconstruct its identities from an external raw-media response.

| Pair | Original -> edited exact recipe | Owner and proving A-ID |
|---|---|---|
| D01 | in_cell([one,two,three]) -> in_cell([merged,three]) | F388 A2 |
| D02 | in_cell([merged,three]) -> in_cell([one,two,three]) | F388 A2 |
| D03 | in_cell([one,two,three]) -> in_cell([two,three]) | F388 A2 |
| D04 | in_cell([one,two,three]) -> in_cell([one,two]) | F388 A2 |
| D05 | in_cell([one,two]) -> in_cell([one,two,three]) | F388 A2 |
| D06 | in_cell([one,two,three]) -> in_cell([merged]) | F388 A2 |
| D07 | in_cell([one,nested,two,three]) -> in_cell([merged,nested,three]) | F388 A2 |
| D08 | in_cell([P("Call the desk.")]) -> in_cell([linked("Write to ","the desk")]) | F389 A10 debt |
| D09 | Exact inverse D08 | F389 A10 debt |
| D10 | Lead. + P("Call the desk.") -> Lead. + linked("Write to ","the desk") | F389 A10 debt |
| D11 | control([P("One."),P("Call the desk.")]) -> control([P("One."),linked("Write to ","the desk")]) | F389 A10 debt |
| D12 | around(linked("See ","the site")+P("Old text.")) -> around(linked("Look at ","the site")+heading("New heading",1,"_Toc1")) | F390 A10 debt |
| D13 | around(linked("See ","the site")+heading("Old heading",1,"_Toc1")) -> around(linked("Look at ","the site")+P("New text.")) | F390 A10 debt |
| X01 | in_cell([one,two,three]) -> in_cell([one,three]) | F388 A2 isolated middle deletion |
| X02 | in_cell([two,three]) -> in_cell([one,two,three]) | F388 A2 first insertion |
| X03 | in_cell([one,three]) -> in_cell([one,two,three]) | F388 A2 middle insertion |
| R01 | Exact issue453case1 synthetic merge pair/package, not just a reduced donor closure | F388 A2, preserve original package helper and rIdLink external relationship |
| R02 | around(table([cell([P("One two three."),P("Four.")])])) -> around(table([cell([P("One two"),P("three."),P("Four.")])])) | F388 A2, reporter one-cell split and original helper/package |

Both reporter inputs use the pinned issue body, including its relationship context. No confidential original is available or requested. Reporter output from released 0.16.4/0.17.0 remains attributed history. Every D row is retained under both donor modes, default Run and Word+ignore_fields+ignore_formatting. Per-cell/story/package destination assertions and actual revision emptiness strengthen the donor helper's diagnostics-empty check, never replace its literal inputs.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C01 legacy | Equal count/kinds, same and changed text, true raw extras and later invalid child | Byte/error-equivalent legacy route, no newdomain preflight | Catch-and-retry alignment or broad raw rejection |
| C02 structure | D01-D07/X01-X03/R01/R02, direct and typed-control cells, nested table anchor | Literal destination cells, retained root/grid/tcPr and second cell, final paragraph legal | Zip truncation, child kind drift, row replacement, trailing paragraph fabrication |
| C03 source | Correct/wrong carriers, aliases, same raw prefix at wrong position, ordered carrier mismatch | Exact source classification and atomic refusal | Prefix-only carrier authority or stripped attributes |
| C04 gaps | Shell comment/PI, interior whitespace, interior significant comment/PI/CDATA/text on either side | Shell retained, whitespace emitted once, significant newdomain interior refuses | Silent parser event loss or edited-side opaque copying |
| C05 boundaries | Complete field positive, partial/shared field negative, disjoint/shared bookmark/comment cases | Existing carried/disjoint policy unchanged | Donor Uncarried relaxation or cross-anchor field pairing |
| L0 setup | Real issue425_guard_fixture textbox path with table/cell, repeated t leaves carrying x:unknown metadata | Actual nonempty captured publications and projection invocation confirmed | Fake hand-built ranges or dead test setup |
| L01 | L0 changed paired p followed by final insertion, no-pPr and existing pPr/rPr, namespace-prefix growth, later sibling | Actual final XML range slices and physical metadata restored, both public destinations correct | Prefix offsets cached before previous-mark mutation |
| L02 | L0 changed paired p followed by final deletion, same variants and repeated text | Actual nonempty Accept/Ids observer reaches the merge branch and carries each retained leaf, removed leaves None, ordinary destination correct | Existing blanket merge refusal, range clearing, equal-text remap or double shift |
| C06 observer bounds | Reject property change and paragraph merge, nontext publication roots, other parent, crossed/retained table, significant internal gap | Existing first refusal and complete source atomicity | Blanket observer enabling or source-discard workaround |
| C07 options | All three granularities, omitted vs explicit Run, each relevant ignore and reporter combination | Existing left bias and source ownership, actual revision kinds/counts | Diagnostics-empty treated as unresolved-revision emptiness |
| C08 lifecycle | Selected author/date/id/all plus retained unrelated revision, both actions, save/reopen/repeat | Correct selected/unselected literal destinations and actual second comparison revision emptiness | Blanket resolution, ID drift or reopen-only assertions |
| C09 public | Same R01/R02/D04/D05 and refusal through Native, installed Python, CLI | Same effective options/values, existing Python mutation handle policy | Native-only proof of bindings or guessed Python method |

For L02 retain the actual wrapped preprojection bytes and actual nonempty ranges. Assert a temporary selected deletion paragraph-mark under the first direct p of the intended qualified tc, a retained terminating p, and observed source leaves in that chain. The real observer result must show that the mark was removed, the chain became the expected single actual paragraph, retained mapped slices equal the rendered qualified leaf elements, removed leaves map None, no temporary revisions remain and later sibling ranges remain correct. Those input/output assertions prove the mandatory merge was reached without inventing an event count or manually constructing a LeafPublication. The old-source result must record the actual observer refusal if that is the first reached failure. L0 failure to reach the observer invalidates the setup rather than producing a nominal PASS.

No Cartesian suite is required. Every structural donor row runs in its two retained donor modes. Character and individual ignore discriminators use bounded R01/R02/L01/L02 and refusal examples. No unrelated collection getter, unit conversion or cache publisher exists in this diff. Other stories and opaque contexts retain existing policy, with positive controlled-cell coverage preventing a blanket wrapper refusal from passing.

## Rejected alternatives

- Catch old cell errors and retry alignment. This changes successful/error dispatch and conceals independent later failures.
- Adopt the whole donor PR stack. Its broader field and heading/link rules belong to independently reviewed stories and unverified claims.
- Prefix-only root carrier recognition or private sentinel copied into Native. Both lose the actual lower owner authority.
- Serialize whole modeled cells or edit row.cells. Both expand source loss and F293/F375 ownership beyond this story.
- Cache offsets before terminal edits, discard leaf proofs, or match equal text. None proves the physical occurrence range.
- Remove the revision observer guard globally. Publication-root transport and unrelated parent/scope modes share that state.
- Defer mandatory L02 to a hypothetical provider. The actual consumer is in this story and no such dependency is approved.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local scoped | regression | Named cell_alignment_* cases and L0/L01/L02 in existing comparison.rs libtest carrier | Actual source-qualified old-source RED and repaired-source GREEN, exact failure cause retained |
| Local scoped | regression/round-trip | Existing lower table.rs carrier cases plus new root classifier controls | Correct and false classifications, unchanged lower XML, additive method calls |
| Local scoped | regression | Existing revision.rs carrier plus actual observer bounds | Current ordinary output identical, Reject/property guard retained, admitted merge ranges exact |
| Local scoped | sensitivity | Real mutants disabling legacy predicate, admitting raw-prefix carrier, dropping nonparagraph anchor, recording premark offset, missing inner/outer merge shift, clearing observers and weakening property refusal | Each named discriminator actually fails under its relevant mutation, no invented mutant result |
| Local completion | workflow | /microscope working and /verify --scoped F-X388, then prepare/integrate | Independent repeat passes reach 0 defects, 0 smells, 0 nitpicks, all HLD impact files updated |
| Final integrated | public/integration | Existing installed Python3.9/3.12 controls with real Document.compare/revisions/accept/reject and strict typed use, existing CLI compare/revision-list/resolve | Same input/options/destinations and refusal, source-built artifact applicability and actual waits |
| Final integrated | contributed acceptance | All 13 donor pairs and reporter packages after F389/F390 readiness | Separate rows/modes, literal package destinations and actual revision emptiness |
| Final integrated | native/schema/oracle | Applicable schema checks and actual user's Word16.115 session, independent producer provenance where promised | Actual application observations, no synthetic native parity claim |
| Final integrated | risk/union | /verify --full, unchanged 49-entry hash harness/seven samples, rustdoc/publish dry-run/.crate size, applicable WASM, installed typing/stubtest and /sprint-review | Once on final integrated source, required F286 NativeAll/PythonAll/RSS/timing and existing thresholds retained |

The gate is **regression**. No tests, builds, prototypes or runtime classifier have run during design. The worker must use existing carriers, pinned Rust1.97.1, --locked --offline --jobs 2, RUST_MIN_STACK=8388608 and its own exclusive target in its claimed worktree. Source-bound failures, actual observer setup, mutant outcomes and background process waits must be recorded honestly. No worker whole-suite/oracle repetition, no new binary fixture, no baseline re-record. Interrupted or refused execution is not a pass.

## HLD impact

- `docs/hld/03-architecture.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/14-development-backlog.md`

## Risk routing

Matched `.claude/skills/risk-routing.md` rows add their exact riders to the final integrated union:

| Trigger | Added obligation |
|---|---|
| Parser/serializer | Read HLD04/06, preserve qualified sequence and unknown subtree bytes, bounded source-gap refusal controls and round-trip proof |
| Published crate API | HLD10 and structural rules, additive CT_Tc method disclosure, cargo publish --dry-run and .crate size assertion |
| XML creation/relocation in multiple parent contexts | Qualified tc grammar, final paragraph, typed control and opaque-wrapper controls, schema/actual Word evidence separate |
| Shared semantic behavior across consumers | Same-input Native/Python/CLI compare/resolve/reopen, real leaf observer and held source policy |
| Grammar/scope/empty collection | Zero/one/many surrounding paragraphs, explicit/default modes and invalid atomicity, no malformed empty-cell repair |
| Compatibility/collection ordering | Pinned donor and reporter sources, exact original ordinal gap order and legacy path, no external parity inferred |
| Contributed PR/new issue | Every B row and all13 literal pairs plus missing discriminators, exact reporter inputs and cross-story debt retained |
| Completion/evidence adoption | Affected policy checks after actual status changes, independent review and final evidence source applicability |

Bindings are exercised but their public conversion/signature is unchanged. The applicable installed/WASM riders are retained in the sprint union. No rendering/font algorithm, feature, crate graph edge, unit conversion, new file/module/trait/generic, cache or performance budget is added. Existing final F286 resource qualification remains mandatory and is not replaced by a new local timing threshold.

## Hash harness

Expected unchanged for the 49 immutable existing entries. New behavior concerns formerly refused comparison inputs. No baseline re-record or intentional existing sample delta is authorized by this contract. Any discovered delta blocks integration pending its own registered/reviewed resolution. Seven sample outputs remain final qualification.

## Implementation checklist

- [x] Independent design contract review and approval before claim, current source/dependency applicability checked.
- [x] Preserve exact indexed branch and write actual source-bound local RED records for new structure and real nonempty observer cases.
- [x] Add the minimal lower CT_Tc classifier and use it from both actual consumers.
- [x] Implement explicit source-qualified paragraph-only alignment and gap/anchor/field/identity admission.
- [x] Implement cell-local final-string leaf assembly and proof-aware terminal mutation with no cleared proofs.
- [x] Implement only the bounded same-tc Accept/Ids observer merge transport, preserve ordinary and Reject guards.
- [x] Prove all local rows, actual mutations and first-error atomicity using existing test carriers.
- [x] Update exactly the listed HLD files, preserve final union/cross-story/native debts and run independent microscope to zero in all categories.
- [x] Perform scoped verification/prepare/integrate under the normal workflow. Final union remains explicit until actually passed.

## Open questions

No unresolved user product question is proposed. Standing INT rulings authorize adopting engineering recommendations and registering every actual finding without interrupting the user. This draft selects the minimal lower classifier, exact legacy predicate and restricted real observer transport. Actual independent full contract pass1 is clean with zero defects, zero smells and zero nitpicks. INT approval follows under the standing ruling.

Q-S961-INT-193 is registered by INT in the shared records at metadata commit df1f0d45 and docs/hld/14-development-backlog.md:10794. It adopts the same-tc Accept/Ids observer direction above with revision.rs:2792-2795 and comparison.rs:24298 evidence, retains ordinary/Reject source policy, and grants no Source or runtime credit. This sole draft owns its concrete callable and proof obligations. Source implementation and real L0/L01/L02 outcomes remain unperformed, not an answered runtime fact. Word16.115 and independent native output evidence remain mandatory final debt, with no claim that donor or internal round-trip results qualify them.


## INT approval

Approved under the standing adopt-INT-recommendation ruling after actual independent full contract pass1, report94df747db9924a45f7fce06390dc2a0171c776e80124ad1359a592d6b7c35fa7. The assessed sole draft was283e6dd2bb8a6f0f5fa74f19c0d11edfc08f4454bad9c0af110728e6693809d3. INT read the entire contract and completed report. Q140/Q193 engineering recommendations are adopted without product-source or runtime credit. No claim, LOCAL provider completion or global draft-gate exception is granted. L0/L01/L02 feasibility and actual outcomes, all local and final evidence and F389/F390 final union debt remain pending.


## INT adoption of the LOCAL amendment

Actual independent bounded amendment review17570a5dd44c1c73b2dae16acc29b979a82e1fdcaf249e1392ea84056f0268fc found0defects,0smells,0nitpicks against full private proposal610141bd and exact approved base2979cede. INT adopts that unchanged gate mechanism under the standing ruling. Only proposal/approval provenance above becomes active. All six substantive gate items and original local/final obligations remain exact. Provider status remains approved and unclaimed. Actual implementation, local evidence, integration and prefix completion remain pending. Final completion ledgers remain unwritten.


## Q-S961-INT-880, reconcile the interrupted claim metadata before implementation

Register under S96.1 F-X388. INT's claim-row parser included later non-delivery tables and stopped after changing only CURRENT_SPRINT. A separate tool invocation incorrectly continued and created partial claim179d1d3d plus its clean worker. No product source or test changed. INT corrects BACKLOG and regenerates summary counts from all751 unique delivery rows, with table headers excluded by their status. Preserve the original partial commit and repair through a normal forward commit. Advance the still-clean worker with fast-forward only to that complete claim and record its exact new Base before authorizing start. No forced Git or history rewrite is allowed.

INT adopts a strict orchestration rule: inspect each tool's actual child exit before launching any dependent tool invocation, in addition to checked child commands inside a script. No new source or acceptance result is supplied. Required post-status policy runs on the reconciled claim and retains its actual result. Source ownership remains comparison/revision/lower table and existing libtest carriers, disjoint from F354 Document/Field/regression. All approved local and final requirements remain unchanged. NextQ881.


## Q-S961-INT-882, qualify the terminal fixture before alignment

Register under S96.1 F-X388 from independent baseline qualification pass1, one fixture defect, zero smells and zero nitpicks. All24 structural pairs reach their actual old cell refusal, real paired L0 passes with two nonempty publications, and the renderer component reaches its own existing observer refusal. The four paired terminal rows instead stop at the earlier significant-source-metadata guard because their unmatched terminal adds or removes its own opaque attribute. These rows supply no alignment or paired-observer RED and establish no new product fault.

INT adopts the bounded test-only correction candidate: use an ordinary terminal with the same repeated text and absent/present paragraph/run property variants, retaining the real issue425 host, changed paired metadata, outside metadata and every terminal insertion/deletion combination. Replace only the terminal opaque-presence oracle with independently specified qualified cell paragraph order, cardinality, text and relevant properties. Keep both public destinations, pending/save/reopen, actual revision emptiness, original/edited atomicity and paired/outside lexical metadata. Preserve the original failed package/receipt epoch and L0 unchanged. Do not select the terminal by equal text or arbitrary source ordinal, relax the existing protected-source guard or change product code.

Freeze the narrow successor source and inverse for different affected assessment before targeted baseline execution. Record the first actual new frontier if another prerequisite refuses. The actual paired L01/L02 preprojection XML, genuine nonempty publications, temporary revisions, terminal mark/partner, actual final ranges/maps, removed-source None and later-owner obligations remain mandatory. The current unmatched deleted-paragraph and granular Delete paths do not themselves supply the required captured removed occurrence. Do not fabricate one, infer universal unreachability, treat the component as paired L02 or drop that requirement. If the successor lacks that genuine relation, retain it explicitly for normal independently reviewed fixture or contract disposition. No corrected runtime success, product repair or LOCAL completion follows this adoption. NextQ883.


## Q-S961-INT-885, actual deleted-arm publication for the paired consumer

Register Q885 under existing S96.1 F-X388 from ended paired-publication-contract-pass1 D1, one defect, zero smells and zero nitpicks. INT adopts the bounded genuine-deleted-arm direction. This append specifies its private mechanism for different affected contract assessment. It does not approve its own amendment, authorize product application or claim implementation/runtime credit. The complete approved prefix, A1-A12, all six LOCAL conjuncts, five HLD files, Q880/Q882 and every local/final obligation remain unchanged. NextQ886 belongs to INT.

### Actual available producer and exact private callable changes

Authoritative source is immutable worker F-X388-implementation1-source-20261124/fixed, comparison SHA256 abf483b99f21730c9434dccea795e55f2a4b426877d51c1e69c680d7a9caddeb and revision SHA256 11f4e7c3221e01e5c98bc211d2067a15352ed6b546ebd23c5a0751a174764cec. Read that packet HANDOVER and the green1 and paired-observation-boundary HANDOVERs before their source/evidence. These are frozen existing carriers, not permission to replace a current whole file. Green1's four focused bodies pass only their reached finite assertions. All nine projection events are retained. No captured leaf maps None and the unchanged outside paragraph supplies no later publication. The component's None/later maps belong to another consumer.

The selected old deleted arm is already produced by paired_run_replacement at comparison.rs:24422-24575: actual original merged CT_R, cloned actual left RunSource, exact left raw/typed selections, deleted_run_xml, publish_run_source in the actual revision-parent scope, then the real generated del wrapper. The two granular callers at :16066 and :20856 retain those operands. Granular Delete at :16078 and :20865 has the analogous real left publication. deleted_run at :25321 converts actual Text members to DeletedText without selecting another source occurrence. No unmatched terminal, equal-text lookup or fresh parse can create this provenance.

Change only the existing private paired_run_replacement return to:

```rust
Result<(String, Option<(Range<usize>, i32)>)>
```

The String is its exact existing output. The optional pair is the actual deleted-arm range within that String and its actual allocated revision ID. It is not a new public carrier or a stored Metadata/RenderState field. On the real non-delegated paired revision path, retain the ID from the existing del allocation and range 0..deleted.len() from the actual successful deleted String before the unchanged del+ins concatenation. Under capture, spell the current IdAllocator::revision body in place as allocate, revision_with_id, generated, with the same arguments/order/errors. Its actual implementation is comparison.rs:851-860. No additional allocation of an ID, guessed next ID, used-set subtraction or ordinal certificate is permitted. The noncapture path keeps its original revision invocation and returns None. The existing Field delegation and projected faithful-publication no-op return their unchanged String with None. No deleted receipt is manufactured for either path. Construct the receipt only after both original publications/wrappers and existing successful formatting report complete. No new fallible qualification moves inside or ahead of those old stages.

Replace the private inserted Boolean operand of emitted_fragment_leaves at :13521 with this concrete private policy, in the same file:

```rust
enum FragmentPublication {
    Direct,
    Inserted,
    Deleted(i32),
}
```

Keep its other seven operands and Result<Vec<LeafPublication>> return unchanged. The three variants distinguish actual direct, generated insertion and generated deletion grammar at existing concrete callers. This is neither an external mode nor a framework. Direct and Inserted execute their original paths, including original insertion/run uniqueness checks. Deleted accepts only the exact actual arm slice supplied by the producer receipt, with the actual allocated ID. It cannot accept a whole arbitrary mixed fragment as deletion by searching for a convenient del element.

### Whole-envelope, source-role and physical association proof

For Deleted, source_fragment uses the same actual destination-parent bindings and read-only comparison envelope as the existing helper. Require its sole direct child to be the actual semantic Word del wrapper, with exactly the expected qualified revision ID equal to the producer's i32, and require its direct successful run selection to be unique and Word-qualified. Resolve attributes in the actual wrapper scope, including IdAllocator's local w binding when present. Do not accept a lexical del/id lookalike or borrow an inherited wrong binding. The bounded opening check may use the existing reader and actual namespace binding helpers inside this substantive helper, not a new parser/validator framework. Retained input revision XML cannot mint a receipt. The real producer call establishes origin, while these checks validate that its actual transported envelope still matches that call.

Continue through the existing publication_parent_at, source_fragment closure, run_publication_roles and source-content helpers at :13567-13647 and :13912-14175. Keep the actual original merged content as the role model, preserving complete selected raw/typed coverage, projected-slot constraints, ordinal existence, scalar bounds, nonempty source_content_metadata and the existing raw-versus-typed filter. For a selected source Text or DeletedText, require the actual emitted deletion leaf to be qualified DeletedText, with the same selected scalar payload under the existing ignore_whitespace rule. This permits only the real deleted_run Text-to-delText transformation. Do not allow a raw child, instruction text, foreign element, metadata-free leaf, unproved slot or arbitrary t/delText equivalence to acquire a record. There is no second source parser, synthetic run/model, source forcing or new global leaf scan.

Each new LeafPublication retains actual left source.owner, original typed ordinal and actual selected scalar interval in physical, plus actual original source/context and emitted payload. The existing action ledger, not the helper's enum or equal payload, supplies logical domains/actions. attach_projection_actions at :16826 must still join that actual physical owner/ordinal to its real projection ledger, and validate_projection_actions at :16855 must still prove both input domains and action coverage. A Replace leaf has the left physical side even when its logical ledger also names the right partner. Delete has only its genuine left input. No new side flag, owner ID, model pointer, default action, fabricated ledger or action-free escape is selected. restore_resolved_leaf_occurrences continues to ignore None maps and validates retained groups as before.

Compute all new ranges with checked coordinate arithmetic. Account for actual temporary read-envelope opening, actual run opening closure delta and actual child-local span exactly once. Validate starts/ends, UTF-8 slicing boundaries, complete qualified leaf span and containment in the actual deleted arm before checked rebase by the producer arm start. Do not use unchecked subtraction or a cached opening length after namespace closure. Keep original source coordinates separate from output coordinates. Existing insertion/direct ranges stay byte-equivalent. A qualification error is the existing Result error at this new observation boundary, never an empty proof vector or a successful fabricated map.

### Actual callers and old-error order

The frozen census is seven paired_run_replacement calls: five production calls at comparison.rs:15357, :16066, :18288, :20527 and :20856, plus two existing tests at :31176 and :32091. Only the two granular calls consume the new receipt. The other three production callers select the String from the tuple without inventing capture, and the two existing tests select the same String with every fixture/assertion retained. Keep Field delegation and projected no-op semantics explicit in the return adaptation. A later actual additional caller requires a recorded census update before dependent edits.

The frozen emitted_fragment_leaves census is two production calls at :16194/:20943 and five existing test expressions at :27996/:28020/:28035/:28060/:28115. The old false operands become Direct and true operands become Inserted, preserving all old fixtures/assertions and source-role checks. The two granular production blocks retain old right Insert/Replace and left Equal/Preserve capture first. Only after that old capture succeeds do they qualify and append the new left deleted-arm leaves. Thus an existing selected-emission refusal still wins over the new deletion qualifier. Their existing unbind_cloned_control_runs boundary and original publisher/diagnostic errors remain before observation as today. New receipt construction itself has no fallible reader work.

In each granular Delete arm, retain a local optional actual wrapper range/ID from its existing left publication and generated del. When capture is active, retain the real ID by the same allocate/revision_with_id/generated sequence at that original point. No second publisher or revision is invoked. In the paragraph path coalesced_words is already false whenever leaf_capture is true (:15650-15651), so this captured Delete owns one actual wrapper. The noncapture word-coalescing branch remains exact and emits no new observation. Inline-control Delete uses the same actual noncoalesced wrapper. Empty/drop/no-source branches cannot create a leaf. A mandatory positive whose actual left source, typed slot or metadata filter is missing fails qualification as a test premise, not permission to fabricate a source or waive the row.

Append the new leaves to that same fragment_publications entry, retain New/period and every prior publication, then use the existing attach_projection_actions and actual paragraph/control interleave. The established cell-local terminal mutation, prefix-sum and root-restoration transport, then story_wrapper shift and physical ordering at :24968-24989 carry both sides into the one existing paired Accept/Ids consumer. Validate the actual generated deletion ID is in that invocation's real temporary set before resolver delivery. Missing selected revision identity is a failed producer/caller proof. No altered revision selection, extra resolver, publication clearing, global shift or RenderState field is introduced. revision.rs:819-865 and :1110-1138 already admit whole qualified t/delText and initialize maps None. Their current source, parent, scope, property and same-tc merge guards remain unchanged.

The new capture is observation and proof plumbing, not new serialized content. Require exact preprojection del+ins bytes, allocation-ID order, generated namespace frame, diagnostics, ordinary noncapture outputs/errors and current F383/F386 guards before and after the change. Retain the original mark/partner and inner/outer fresh-update suffix shifts. Do not reopen property replacement, broaden raw/public Source admission or patch the renderer to obtain a record. A concrete source/type/cleanup contradiction returns to INT before a different mechanism is implemented.

### Required paired discriminator and retained qualification

Keep the original unchanged repeated-text outside paragraph and its exact lexical/source/property oracle. Add a genuinely changed paired paragraph physically AFTER the terminal merge chain inside the same real issue425 host, with compatible metadata-bearing actual typed leaves on both inputs. Its changed scalar uses normal admitted comparison so equality/retained-source shortcuts cannot substitute for a new publication. Independently identify that later physical source owner/ordinal, its actual emitted range and its final map, never by a repeated value or blanket outside-text assertion. Keep all four existing terminal/property rows and their original public destination controls.

The actual paired L02 body must retain preprojection bytes and genuine generated left DeletedText under its selected del ID, prove that publication's actual left physical source/scalars/action ledger, and show its final map is None. Retained chain leaves must map to exact qualified leaf slices after temporary paragraph-mark removal and the actual same-tc two-to-one merge. The real retained terminating paragraph, selected mark and both child/parent offset effects must be observed. The later changed owner must appear in the SAME resolver invocation and map to its own exact final bytes without a second/global shift. Preserve New/period and unchanged outside-control metadata. L01 retains its own actual insertion behavior, not deletion-merge credit.

For both public destinations retain independent literal text/order/properties/opaque XML, source/package and held-owner atomicity, pending-save/reopen, resolved-save/reopen and actual empty story_revisions on subsequent comparison. Add bounded genuine caller controls for Replace versus Delete, missing/foreign/wrong-ID wrapper refusal, Direct/Inserted unchanged behavior, Field/no-op None receipts and physical-owner mismatch against the existing ledger. No manually constructed LeafPublication or fake Source may supply the positive. Private negative mutation of an already genuine receipt is a refusal discriminator only, not public input admission.

Meaningful compiled sensitivity must include omitted new deleted capture, wrong left/right attribution, wrong arm/envelope rebase and an accidental global later shift, each failing its actual named semantic assertion with exact restoration. Preserve original planned mutations, scoped strict checks, full independent implementation microscope and every original local obligation. All existing risk-routing rows remain, especially shared semantic projection, qualified XML relocation, source/owner identity, grammar and atomicity. HLD03/04/10/12/14 must describe only the implemented private proof transport and unchanged public behavior at verification. No additional HLD file, public API, product file/module/trait/framework, global scan, source authority or quota is selected.

The ended report's finite first GREEN remains valid for its exact source/input/artifact. This amendment and every prospective case are UNIMPLEMENTED and UNRUN. They do not complete A6/LOCAL2, any of the other six LOCAL conjuncts, independent full microscope, provider completion, final 13-pair union or final Word/schema/installed/49/seven-sample/F286/CI/SemVer/sprint gates. Different affected contract assessment must end before Root authorizes the dependent source change. No new approval, source grant, runtime claim, status or ledger change is authored here.


## INT adoption of Q885

INT adopts the exact private amendment after the different Q885 deleted-arm contract assessment reports zero defects, zero smells and zero nitpicks. The original approved prefix and all LOCAL and final obligations remain intact. Each actual deleted observation must be bound to its containing generated wrapper and that wrapper's selected ID in the real temporary set, not merely to some member of the set. No renderer scope, public API or source-authority relaxation is approved. First author and qualify the genuine paired discriminator against the current capture path, batching its actual predecessor RED with the ready bounds tests. Dependent deleted-arm implementation follows that concrete qualification under INT's source lease. Preserve the first four-body GREEN and every failed epoch. NextQ886.


## Q-S961-INT-887, classify the later observed leaf by its real role

Register under S96.1 F-X388 from Q885 paired-fixture source pass1 D1. The genuine changed later paragraph will publish retained qualified Text and actual selected DeletedText after Q885. Its current marker-only oracle wrongly requires every later map to be Some. INT adopts restricting retained-later count and exact map/slice checks to actual qualified t, while separately proving actual later delText belongs to its generated selected deletion wrapper and maps None. Keep physical owner, source metadata, ordinal, exact ranges, unchanged outside control and all four rows. This test-only correction supplies no product or runtime result and must preserve the original failed source epoch. NextQ888.

## Q-S961-INT-888, assert retained merge-chain coordinates directly

Register under S96.1 F-X388 from the same ended review D2. The new paired test omits direct Some-map, whole qualified output-leaf, exact slice and presence checks for retained New and period publications in the merge chain. INT adopts actual physical leaf/owner and qualified cell ancestry plus paired metadata selection, followed by explicit expected payload, Some map, whole qualified output leaf and exact input/output bytes for both retained records. Require actual L02 merged-owner and L01 placement. Equal text alone never selects source authority. Preserve deleted None, genuine retained later-owner and all public lifecycle assertions. Freeze a narrow successor and complete different affected review before the combined old-capture baseline. Product capture remains unchanged, with all prior acceptance and final debt retained. NextQ889.


## Q-S961-INT-890, require modeled source ancestry in the observed merge

Register under S96.1 F-X388 from opaque-ancestor bounds pass1 D1, one product guard defect, zero smells and zero nitpicks. The actual observed merge accepts Word run/text beneath a foreign opaque owner and returns retained maps, contradicting the existing source-authority contract. For ordinary documents semantic_element's note-admission fallback alone does not prove modeled ancestry. Preserve that actual successful-but-disallowed result as the predecessor failure. The missing-partner and later nontext checks in this body remain unvisited until repaired execution reaches them.

INT adopts strengthening only observed_cell_merge_chain with the existing modeled authority of the qualified tc, direct paragraph owners and each observed scalar's actual qualified run owner, while retaining all semantic, scope, grammar and offset checks. Scalar t/delText need not themselves be structural modeled elements. Change no global semantic_element, note policy, parser, public API or ordinary empty-observer statements. Keep the refusal fixture unchanged and add or retain exact same-input ordinary empty-observer and admitted paired/component controls. Fresh affected execution must prove the opaque refusal and visit the remaining rows. Implement this bounded guard alongside the separately reviewed Q885 publisher repair, preserving their distinct source and runtime evidence. Full LOCAL6, independent microscope, mutation, scoped and final obligations remain due. NextQ891.


## Q-S961-INT-891, qualify the nontext publication before its merge refusal

Register under S96.1 F-X388 from nontext-publication bounds pass1 D1, one fixture/first-error oracle defect, zero smells and zero nitpicks. The selected ordinary First run has no complete Complex Field. publication_root_indices correctly rejects it before observed-cell merging, so its current expected downstream message is wrong. Preserve this exact invalid input as a constructor negative and assert the exact existing complete-field error. It supplies no reached valid-nontext merge coverage and establishes no new product defect.

INT adopts adding a separate genuinely serialized or produced complete Complex Field under the selected kept insertion in the same actual first-cell merge chain. Derive all actual direct publication roots from the real selected revision parent, prove full coverage and actual publication_root_indices success before the deciding resolver, then require the existing precise nontext paragraph-merge refusal with the actual paragraph mark and insertion IDs selected. Keep the retained terminating paragraph and ordinary observer behavior. Change no constructor, parser, source authority, guard or public API, and manufacture no Source or LeafPublication. Freeze the affected test successor for different source assessment before batched execution with the remaining receipt/owner/mode controls. Actual constructor qualification and the intended downstream frontier remain mandatory, with all prior evidence, LOCAL6 and final debt preserved. NextQ892.


## Q-S961-INT-895, preserve the test-only mutability compiler correction

Register under S96.1 F-X388 for the first remaining-controls CHECK's four E0596 errors. Newly authored edited bindings called Document::to_bytes, whose existing signature requires a mutable receiver. No library build or body ran in that failed epoch. INT adopts only four let-mut binding corrections, with exact full-file inverse and product, Q891 fixture and every assertion unchanged. The successor CHECK passed before actual builds and bodies. Preserve both epochs and assign no semantic credit to the compiler failure.

## Q-S961-INT-896, provide a current typed owner for Field delegation

Register under S96.1 F-X388 from the remaining-controls runtime2 Field fixture frontier. Bare cached_result assignment on Field::new lacks a current ordered or proved contiguous run owner, so the existing publication refusal correctly precedes the intended delegation check. INT adopts normal Field::from_raw Simple construction plus an actual typed cached CT_R owner on each side. Keep the Field-delegation no-arm and faithful projected no-op assertions, exact receipt/ID/source/noncapture checks, product guards and source authority. Freeze the two-fixture successor for different affected assessment before targeted execution. No expected error or product admission is weakened.

## Q-S961-INT-897, supply the option fixture's literal sentinels

Register under S96.1 F-X388 from the same batch's first whitespace option resolution. The shared donor reader correctly requires Lead. and Tail. around its controlled table, but the newly authored option input omitted them. INT adopts adding those actual literal paragraphs while preserving the reader, cell payloads, individual ignore policies, left bias, complete field/comment destinations and all existing assertions. If physical body indices change, retain the actual table owner instead of treating a new sentinel paragraph as that owner. Other four passing bodies and Q891 stay exact and reusable. This is a test-only correction with a frozen full inverse and independent affected assessment before targeted bodies. NextQ898.

## Continued Q896 source-backed caller adoption

INT fully read Q896 outer-source contract pass1 and adopts its existing normal SourceSnapshots.body preparation for actual parsed Simple DATE fields in both real input roles. Keep actual live Field references, matching physical parts, spans and bindings, reader-created outer occurrences and all current guards. Do not supply hand-authored occurrence maps, forced Source or paired_field_story. The first correction reached the next missing fixture prerequisite, not a product defect. Successful Field None delegation and the later faithful no-op remain unperformed. Q897 individual options now pass and retain their finite applicability.

## Q-S961-INT-899, observe the Field fragment in its actual namespace context

Register under S96.1 F-X388 from Q896 parsed-field source pass1 D1, one fixture observation defect, zero smells and zero nitpicks. The normal parsed/source-frame preparation is otherwise sound. Its new word_ids call reads the inner publisher fragment without the actual inherited field_context, so a correct parent-scoped publication need not supply standalone qualified IDs. No runtime or product failure is inferred.

INT adopts only a read-only source_fragment closure of the actual field_output using the actual field_context before the existing qualified word_ids scanner. Retain exactly two revision IDs, the unchanged original output and input assertions, normal reader-created ownership, no forced local declarations or metadata flags, and the later faithful projected no-op. Freeze the narrow successor and inverse for different affected assessment, then require real targeted successful delegation and all remaining assertions. Preserve prior failed epochs and every full LOCAL6, scoped, mutation, microscope and final gate. NextQ900.

## Q-S961-INT-902, prove the successful indexed predecessor bytes

Register under S96.1 F-X388 from full microscope pass1 D1, one evidence defect, zero smells and zero nitpicks. Existing controls prove retained raw content, literal destinations and first-error atomicity, but the promised same-input successful predecessor/fixed byte comparison is missing. Source-preserved indexed statements do not replace that executed observation. No product byte regression is inferred.

INT adopts retaining every current control and obtaining a bounded actual claim-Base versus fixed comparison of the same admitted indexed input, options, author and time. Compare complete successful pending output bytes and applicable diagnostics, plus exact existing error observations with their true first-error and unvisited limits. Use normal existing test carriers and independently bound source/artifacts, with a unique target for any distinct verification tree. No old helper/controller, new shipping file, baseline rewrite or source-equivalence substitution. Freeze the concrete source/input recipe before the finite execution grant. Keep A1 and microscope open until actual evidence and affected review close the finding.

## Q-S961-INT-903, distinguish mutant and restored source coordinates

Register under S96.1 F-X388 the M01 semantic-summary coordinate mismatch. The immutable raw M01 panic is comparison.rs:36799, while CLASSIFICATIONS labels comparison.rs:36802 from the restored source. INT adopts the raw mutant coordinate for the actual frontier and retains the restored-coordinate context separately. The actual structural refusal, all result/status/restore records and semantic classification are unchanged. Preserve both immutable seals rather than editing historical evidence. NextQ904.

## Q-S961-INT-904, use the pinned digest formatting contract

Register under S96.1 F-X388 from Q902 indexed-source pass1 D1, one source/type defect, zero smells and zero nitpicks. The temporary hash closure repeats the unsupported sha2 0.11 digest Array LowerHex spelling already exposed by Q842. This review is source evidence, not a newly executed compiler failure.

INT adopts only the existing byte-iteration lowercase hex spelling for the same digest bytes. Preserve the 64-character lowercase SHA256 meaning, actual input/output assertions, source epochs and all-exit exact restoration. Freeze a successor with both identical-tail images and their full insertion/removal equations, preserving the prior seal. Require affected assessment before the finite two-epoch execution. No dependency, helper, file, product behavior or baseline changes. NextQ905 reserved for the separately assessed F349 writer finding.

## Q-S961-INT-906, read the actual fallible ZIP entry name

Register under S96.1 F-X388 the first Q902 Base CHECK E0599 in the temporary observation tail. The pinned ZIP entry name call returns Result<Cow<str>, ZipError>, so direct to_owned cannot compile. No LIB, catalogue, body, input export, current epoch or byte differential ran. Actual owned children ended and all eight current files plus tail removal were restored exactly. Preserve that failed compiler epoch.

INT adopts only entry.name().expect with the actual captured-name label followed by into_owned. Preserve exact decoded entry names, payloads, hash meaning, comparisons, source epochs and all-exit restoration. The nine-member successor updates both identical-tail images and full equations, with no product or expected-value change. Actual independent affected assessment and a fresh finite two-epoch grant remain required. No compile failure supplies semantic or compatibility credit. NextQ907.

## Q-S961-INT-909 and Q-S961-INT-910, retain equivalent deleted-arm conditions

Register the two strict Clippy collapsible_if findings at comparison.rs:16351 and :21163 respectively under S96.1 F-X388. INT adopts only equivalent left-to-right let-chains for the same deleted-arm and actual left-source conditions. Preserve every body statement, evaluation order, error, metadata and publication. No suppression or extra branch is authorized. The actual first scoped attempt remains fmt pass and Clippy101, with no successful scoped gate inferred.

## Q-S961-INT-911 and Q-S961-INT-912, retain one actual observer range

Register the strict Clippy single_range_in_vec_init findings at revision.rs:5527 and :5634 respectively under S96.1 F-X388. INT adopts std::slice::from_ref on the same root or leaf Range expression. Keep one Range item and every actual negative-control argument/assertion. Do not use the suggested Vec of scalar indices or a lint suppression. Freeze the four-site successor and complete inverses for affected assessment, retaining all prior exact source evidence and qualifying only checks affected by the mechanical changes. Fresh successful strict checks remain mandatory. NextQ913.


## Worker local preparation checkpoint

The approved local implementation and finite evidence are ready for normal structured handoff. Actual claim-Base structural refusals and the qualified missing-deleted-publication RED are retained. Current Native structural, physical owner, option, Field/marker, source/receipt and observer controls passed. The real paired L0/L01/L02 includes four mark/property rows with actual deleted None, retained New/period and later-owner maps. Thirteen compiled semantic variants failed their named controls and restored source exactly. Actual same-input claim-Base/current indexed pending and both resolved archives, all thirty entry payloads, diagnostics, counts and exact errors are byte-equal under Q902.

Independent full microscope pass2 reports zero defects, zero smells and zero nitpicks. Its Q909-Q912 mechanical successor equivalence retains historical evidence identities without inventing fresh executions. Actual current scoped fmt, strict all-target/all-feature changed-crate Clippy, prose, adapter drift and diff checks passed. HLD03/04/10/12/14 are implemented and reviewed. Source66fb0660/revisionc8d9229b/lower0c7e928d and HLD5 remain frozen.

The final checklist item remains unticked because structured handoff, Root integration and the actual LOCAL6 ancestor/prefix record have not been consumed. This plan stays approved and the feature stays in-progress. All original named final obligations remain pending, including installed Python3.9/3.12 and CLI, F389/F390 and the thirteen-pair union, Word16.115/schema/native, immutable49 and seven samples, final-source F286, applicable API/SemVer/package/docs/size/WASM, hosted CI/three-host union/version/full verify/sprint review/close and policy environment debt. No delivery ledger, provider completion or final acceptance is claimed.

## INT genuine LOCAL6 provider implementation checkpoint

All six local conjuncts have their actual required evidence. Sourcec01f109e and readyhandoff1619d727/da02de59 validated, then integration9d6c70db consumed the handoff. Product identities are the reviewed66fb0660/c8d9229b/0c7e928d. The approved contract survives with only local checklist completion, and HLD03/04/10/12/14 preserve the canonical parent plus the exact reviewed worker intent. This integration is an ancestor of the current sprint tip and must be an actual ancestor of F389 Base before its claim.

Under WORKFLOW the provider implementation may be completed in the existing run state and done delivery cells solely to satisfy the dependency edge. This plan remains approved. The historical worker-preparation checkpoint above records its earlier pending phase. No final delivery, oracle or global gate is claimed and AS_BUILT/SPRINT_TRACKER wait for actual final acceptance. Known policy environment failures and every named installed, Native, donor13, Word/schema, API/SemVer/package/docs/WASM, hash49/seven-sample, F286, hosted-CI/three-host/version/full verify/review/close rider remain pending.

Continued Q880 metadata guard: INT first stopped on the F-ID table header before writing derived backlog counts. Exclude that header explicitly, then validate all752 unique delivery rows and their exact done/in-progress/pending/archived totals before adoption. The corrected tally is624/38/86/4. No invalid derived count was written, and this is not product evidence.
