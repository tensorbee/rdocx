# F-X404, Resolve Word paragraph moves across paired native range boundaries

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

## Problem

Q-S961-INT-1306 registers the independently classified main renderer defect in `.claude/reviews/F-X392-word-donor-resolution-classification-pass-1.md`, SHAf9b91d3454a9ece6255b2104a0914f2dcfe4aead2dd380646cfd30b910ac7a41. The actual Word donor opens, lists eight revisions and survives pending save/reopen with its physical graph intact. Fresh Native Accept returns `paragraph mark removal requires an adjacent paragraph`. Reject is unvisited. The observed limited public snapshots are unchanged, not a full-package or held-object atomicity proof.

At `crates/rdocx/src/revision.rs:3992`, a selected MoveFrom paragraph mark starts ordinary paragraph merging. Its next physical sibling is the legal moveFromRangeEnd, so `:4055` rejects it before reaching the following paragraph. The main render at `:679` precedes ordinary note removal at `:692`. F404 fixes this general renderer boundary. It does not select a comparison producer/refusal, widen F391 note-owner grammar, or claim complete F392 donor resolution.

## Spec reference

- `docs/hld/03-architecture.md`, operation-local physical owner/source lifetime and staged publication, opening section and current comparison/resolution source-owner policy.
- `docs/hld/04-opc-and-packaging.md:2107-2117`, authoritative main source, namespace relocation, candidate reparse, atomic publication and preserved unrelated parts.
- `docs/hld/10-bindings-spec.md:3320-3337`, all-story revision membership/count and Native/Python/CLI consumers, and `:3479-3482`, public selector boundary.
- `docs/hld/12-testing-strategy.md`, opening source-sensitive/pending-note qualification rules and final integrated gate separation.
- `docs/hld/14-development-backlog.md:17004`, complete F404 registration and Q1306 scope.
- `.claude/plans/F-X391-design.md:63-98`, deliberately closed ins/del note-owner proof, not move-wrapper authority.
- `.claude/plans/F-X392-design.md`, Exact input identity and ordinary consumer/selector boundaries. Its full donor/producer/notes gates remain separate.

## Source applicability and native evidence

Pinned actual donor7c2b7cae40687725d1c933b90843767cd2531bccced2530f523b062d71547642,15219 bytes, is in `.claude/scratch/F-X392-word-donor-protocol1-20261128/EXECUTION1`. Root authored it using installed Word16.115.2 build26112215 by actual tracked Cut/Paste, Save As, close/reopen without repair and final close. This is genuine Word action from a constructed controlled source, not an external/reference-only-swap donor or comparison output. UI receipts are Root's observations, not this designer's independent UI execution. AX range metadata and filesystem screenshot files were unavailable and are not invented.

NATIVE2/HANDOVER.md was consumed before actual records. Manifest2725c69b1cd9e75529d3df9c57d0841c07c82f7ea36b500c9ca07fdaf4ff11f1 authenticates21 payloads. Corrected qualifier sourcee5ccb000, fresh no-default integration artifact71cb1f68, build/catalogue0 and body101 identify the actual epoch. Public read/save/reopen passes. The actual Accept error is at NATIVE2/BODY.stderr:19, limited available snapshots at :20, and first required-success assertion at :22. Reject and all later successful endpoint assertions are unvisited. An error is not successful support or automatically a complete renderer RED/GREEN pair.

Current revision.rs4acc8bac81e01b2ccfa7da2e8f5d344e8645c252cf46ca189d9fca522189083a is byte-identical to executed archived83d revision.rs. Current comparison31c31b74 and executed c2c35641 have identical whole shipping prefixes before their test modules, SHA891ea257a26348ef430706d57915df275704581ffa3cffcdf13eb6ee966fa0e8. Reauthenticate these exact affected sources and call sites at eventual claim Base. No held/removed worker or historical archive campaign is required. F387's running worker and F378's comparison lease must be coordinated before any F404 source claim.

The observed main graph has MoveFrom0/2, ref1 in source paragraph1, MoveTo5/7 and ref2 in destination paragraph3, both offset36. Source range1 and destination range6 share name move246802267. Each range end is a direct body sibling after its paragraph. Notes retain both physical normal definitions1/2, specials-1/0 and internal rId4 footnotes relation. These actual identities must never be normalized to the constructed original2. The independently fixed semantic destination order is amber/cobalt/A/jade for Accept and amber/A/cobalt/jade for Reject.

## Behavior contracts and evidence

| Boundary | Exact rule | Primary source or current owner | Required evidence |
|---|---|---|---|
| Range endpoint placement | Qualified moveFromRangeEnd and moveToRangeEnd may be direct block-container children, not paragraphs | ISO29500-1 clauses17.13.5.23 through17.13.5.28, Microsoft primary reference below | Actual native main topology plus independently literal no-note counterpart |
| Paragraph move mark | pPr/rPr MoveFrom or MoveTo owns the paragraph's moved existence separately from its content wrappers | Microsoft MoveFrom/MoveTo paragraph references below | Different source/destination pPr/style/root metadata and retained sentinel shell |
| Selection | Existing All, exact author, inclusive RFC3339 dates and i32 id semantics. No new selector or equality-based grouping | revision.rs:561-598 and RevisionScope::matches at :1241 | Full pair selected versus mark/content/counterpart partial selection |
| Counts | Count actual selected revision elements once in existing RenderState.resolved, never range markers, owners or the qualification scalar. Equal numeric ids do not collapse occurrences | Existing RenderState.resolved element-index set, qualification-only revision_count has no authority to replace it | Four main revisions for the fixed simple group,130 actual occurrences with64 wrappers per side and four endpoints,0 second resolution |
| Unproved shape | No new exemption. Preserve existing renderer behavior and first errors | Existing paragraph merge/leaf/publication guards | Unknown/opaque/missing/crossing/unselected near twins |
| Notes | No whole-note ownership or definition removal is inferred from a moved paragraph or equal text | F391 closed grammar and F392 identity contract | Genuine donor main boundary qualified separately from full-note result |

Browsed primary Microsoft Open XML SDK3.0.1 reference pages on2026-11-29: [MoveFromRangeEnd](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.movefromrangeend?view=openxml-3.0.1), [MoveFrom paragraph](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.movefrom?view=openxml-3.0.1) and [MoveTo paragraph](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.moveto?view=openxml-3.0.1). They support legal parent placement, paired named ranges and distinct paragraph/content semantics. They are not evidence of Word Accept/Reject endpoints or a full SDK validation already performed.

## Approach

### Finite positive grammar

Qualify a complete source/destination pair from the actual current XmlTree. Each side contains exactly one actual paragraph with one direct pPr/rPr move mark of the corresponding direction and nonempty same-direction direct content revision wrappers. Existing actual RevisionMetadata and namespace qualification apply. There must be exactly one start/end of that direction/id in the relevant story, and one unique opposite-direction range with the same nonempty qualified name. Source/destination paragraphs are distinct and belong to the same immediate admitted block container. Range attributes are namespace declarations and qualified id, start name, optional author/date and correctly bound optional w16du:dateUtc only. Unknown or foreign range metadata declines this proof, rather than authorizing deletion of opaque attributes. No matching by paragraph text, author/date equality, global pointer, note id or comparison provenance.

For this initial bounded route, a range start is either the direct block sibling immediately before its paragraph or the first substantive paragraph child after pPr. The end is the direct block sibling immediately after that paragraph. XML whitespace may occupy these boundaries. A start/end enclosing several paragraphs, a crossing/overlapping range, additional independent boundary element or duplicate identity/name makes the new proof unavailable. Several disjoint complete pairs are supported. Inline-only ranges without a paragraph move mark remain the existing inline revision path.

Substantive paragraph content outside the matching selected content wrappers is not silently removed. Unknown/foreign children, raw comments/PI, independent bookmark/permission/proofing ranges, conflicting marks, unselected nested changes or section/numbering changes outside the selected payload block this route. Namespace declarations and observed source-local paragraph metadata w:rsidR/rsidRDefault/rsidDel/rsidP and w14:paraId/textId are passive shell context. The initial shell grammar permits optional pStyle with its qualified val, and one rPr containing its one move mark plus optional finite rStyle/b/i values under the existing lexical rules. No sectPr, numPr, property-change wrapper or duplicate property child is admitted by the new whole-paragraph proof. These retained paragraph properties remain with their own paragraph. Other independent opaque shell payload prevents a new whole-paragraph removal rather than being discarded. Payload inside a wholly selected content revision retains the existing descendant validation/removal semantics. No new general revision grammar is introduced.

Admitted block containers are actual modeled Word body, hdr, ftr, comment, normal footnote/endnote, txbxContent and tc, plus block sdtContent under those containers. A block sdtContent must have the actual paragraph/block ancestry with no intervening paragraph or row/table-only discriminator, not merely the same local name as inline sdtContent. Reuse existing story admission and semantic_element checks. Special notes, unmodeled wrappers and malformed placement remain existing behavior. Pairing never crosses containers, stories, cells, notes or textbox hosts. Within a normal note this route can remove only one moved paragraph while its paired retained paragraph remains in that same owner. It cannot retire the note definition or widen F391.

The new positive rule requires the complete set of actual source/destination paragraph marks and content revisions to match the current scope. Partial selection does not authorize whole-pair cleanup. It returns to the existing renderer with unchanged behavior, even if that behavior is the old adjacency error. Missing/ambiguous pairing similarly does not create a new global refusal. Full-group completion, not selected text alone, authorizes retirement of its four actual range endpoints.

### Concrete private mechanism and dataflow

Use existing revision.rs and its tests. No new public method, binding payload, source file/module/crate, trait, generic or feature flag. One concrete private record and classifier are proposed to keep the two real renderer entry paths on one policy:

```rust
struct ParagraphMove {
    removed: usize,
    retained: usize,
    ranges: [usize; 4],
    revision_count: usize,
}

impl XmlTree<'_> {
    fn qualified_paragraph_moves(
        &self,
        resolution: Resolution,
        scope: &RevisionScope<'_>,
    ) -> Vec<ParagraphMove>;
}
```

All indices refer to elements of this one borrowed current XmlTree/source. revision_count is a qualification-only scalar accumulated while checking every actual selected occurrence in the disjoint candidate paragraphs. It replaces unused stored occurrence indices. Retain the existing debug minimum check at both entries, with no new release refusal. Complete directional mark/content structure already establishes that minimum. Public counts still come exclusively from the existing RenderState.resolved element-index set, never this scalar. The record supplies no persistent source authority, package ownership or note proof. The two current consumers are resolve_revisions_with_note_publication and render_with_source_ranges, which initialize RenderState for public and private/observed rendering. A complete positive record is indexed by its removed paragraph in an operation-local HashMap. Its four range indices populate an operation-local HashSet. Both are owned by RenderState and die before this tree/source is released. No global cache or new lifetime parameter is required.

Build the classification once after each entry's existing parse/admission/leaf or publication-root validation, preserving those first errors. Inventory actual qualified endpoint names/id/name, paragraph indices and revision occurrences once. Existing word_attribute is sufficient for scoped attribute reads. Unavailable, malformed or duplicate candidate facts decline the new positive record rather than introducing a new eager error at an unrelated source location. Existing fallible parsing/render validation remains authoritative when reached. Do not search the whole document afresh for each paragraph or scan independently for each selector.

Before the generic paragraph-mark merge branch in render_inner_with_namespaces, a positively indexed removed paragraph uses validate_selected_descendants exactly once with existing discarded semantics, then emits no paragraph bytes. It advances only over that exact paragraph, without consuming or merging the next paragraph or a table. Counts still come from existing rendering of its actual selected descendants. A retained paragraph follows ordinary rendering, preserving its actual QName, pPr, attributes, namespaces and content while selected wrappers/mark retire normally. The retained neighbor is never rewrapped inside the removed source shell.

In render_with_namespaces, the four positively indexed completed range elements emit no bytes. No other range/opaque element is skipped. A start inside the removed paragraph is already discarded with its owned shell, and is not counted or removed twice. Range marker retirement contributes no revision count. Existing namespace relocation of retained descendants remains unchanged. The generic adjacency guard and table/merge code remain intact for every unqualified paragraph and ordinary ins/del paragraph mark.

### Leaves, publication roots and errors

The whole-paragraph route does not bypass setup validation for leaf ranges or publication roots. Complete selected leaves inside a positively removed paragraph map to None under existing discarded semantics. Actual retained leaves outside it keep their physical owner and shift through the existing render offsets. A retained destination leaf must not inherit the removed paragraph's namespace context. Crossing, partial, invalid, duplicate or unsupported roots retain their existing first setup/refusal. No observed leaf or publication root is manufactured from matching text.

Existing nonempty-leaf merge restrictions remain unchanged outside the positive whole-move rule. A leaf/publication input that reaches the new rule needs its own actual mapping discriminator. Ordinary table-row removal, paragraphs merging across a removed table and terminal-paragraph protections keep their existing algorithm and errors. An unrelated table between range end and a neighbor is not a newly ignored token. Unknown interposed boundaries block the new proof and preserve the old source decision.

Classification never validates an unselected property envelope eagerly. The positive record requires full scope matching but does not allocate revision ids or mutate source. Existing descendant/property/namespace errors execute at their normal rendering boundary. A failure anywhere before the existing sole candidate commit leaves incoming package/live document state unchanged. Local negative tests must inspect actual available part bytes, typed values and a meaningful held handle where supported. Equal unavailable projections or successful branches alone do not prove error atomicity.

### Work budget

For E parsed elements, R namespace-qualified move range endpoints and D ancestor depth, first query the existing element table for the same endpoint predicate. With R=0 this visits E elements, returns no new pair and allocates no classifier index arrays or endpoint metadata. With R>0 this precheck visits only through the first endpoint, then one complete element/child-edge inventory builds the current story, child-slot and boundary-prefix indexes. There is no XML reparse or repeated whole-story scan per pair. Ordered endpoint grouping/indexing is expected O(R), subject to actual owned key bytes. Candidate paragraph subtrees remain disjoint and are inspected at most once. V selected occurrences are bounded by E and contribute a scalar count, not a V-sized stored vector.

Additional classifier peak storage is O(E + R + N) for R>0, where N includes actual owned endpoint names/keys and maximum live namespace/decoded-attribute helper storage. Explicitly count the two E-sized vectors, the E+1 prefix vector, endpoint indexes, overlap components/set, candidate records, output vector and transient property/scope data. The preexisting XmlTree is excluded from this additional allocation statement. After classification, installed move records and retired-endpoint sets retain O(R) indexes and fixed scalar records. Existing RenderState.resolved may still retain O(V) actual selected occurrence indexes during rendering. That is unchanged actual counting, not a claim that whole resolution has no V-sized storage.

The original O(E + R*D + endpoint opening bytes) shorthand is insufficient for arbitrarily wide ancestor declarations under existing ordinary_note_attributes/source_scope. Use expected O(E + R*D + L + B + H) additional classifier work, where L is the actual reached endpoint/shell/revision metadata and owned-key byte work, B is the actual raw source-byte predicate visits, and H is the actual existing namespace helper work: ancestor visits, scope/vector copying, prefix comparisons, namespace cloned bytes and scope-table/attribute processing. Do not rename declaration width as depth or call H free. The finite wide-root control must expose the actual quadratic prefix-comparison component of current merged_namespaces rather than hide it behind a constant marker. No namespace-helper algorithm rewrite, new public/helper API, Source grant, quota or resource-limit increase is selected. B covers endpoint interior whitespace, paragraph-to-range adjacent gaps, and every reached interchild/trailing shell gap inspected by whitespace and plain_children. Charge each actual byte predicate evaluation, including repeated visits to the same physical byte and reached declined candidates. Count only the prefix through the first nonwhitespace byte on an early stop. Empty ranges and branches not reached contribute zero. The prior XmlTree parse does not pay for these additional scans. B is distinct from metadata L and namespace-helper H. No full-gap length or constant per-candidate counter may substitute for actual visits.

Deterministic A10 controls cover R=0 with increasing unrelated paragraphs, one/four/many endpoints and independent pairs,64 selected wrappers per side at fixed R=4, increasing actual ancestor namespace width, and fixed-E/R/D/V/attribute whitespace padding0/8/256 at endpoint interiors, paragraph shells and adjacent range gaps. The raw-byte control below measures actual B with short-circuit/multiplicity. Counters must increment at real loop/helper/allocation-cardinality sites, including early/failed candidates, not one fabricated unit per pair. Keep all semantic/count/selection/whole-paragraph/own-shell/range retirement and first-error assertions. Existing parse/depth/source/resource guards remain unchanged. Final F286 resource/RSS/timing acceptance remains mandatory and is not substituted by these deterministic counters.

### Fixed-shape raw-byte discriminator

Use the independent admitted direct no-note pair with K=1, four endpoints and fixed property/namespace/attribute values. Before freezing the literal, choose paired endpoint tags at all three padding values, so tag shape, E/R/D/V, attributes and source-element ordering stay constant. In three independent axes insert n ASCII spaces for n=0/8/256 into only one selected source-side location: the paired moveFromRangeEnd interior, the paragraph gap immediately after pPr and before its first selected content wrapper, or the direct sibling gap between the source paragraph closing tag and moveFromRangeEnd. Keep all other source bytes constant apart from unavoidable physical offset shifts. These are source-derived prospective controls, not actual runtime facts.

Observe B at the existing endpoint interior predicate and inside the shared whitespace byte predicate reached by side/plain_children. Increment only for each real is_ascii_whitespace evaluation. For the successful isolated literal, each chosen location is reached once, so the additional B over n=0 is exactly n for each independent axis. Retain the earlier structural/helper/selection counters separately. Each padding value must preserve qualification, actual count4, complete selected wrapper/mark retirement, exactly four paired range retirements, correct retained own shell/neighbors, both public A/R save/reopen outcomes and repeat0. No new parser acceptance or error is inferred from a raw source counter.

Add one private classifier negative at the adjacent source-paragraph/range gap with eight leading spaces, one ASCII X and256 trailing spaces. The XML character data adds no element, endpoint, revision or attribute. The owning whitespace call, if its unchanged earlier premises are reached, must report exactly nine byte predicate visits and false, never265 or the full available gap length. The candidate is not qualified, the destination-side walk after that failed source side is unvisited, and no installed pair/range record is created. This is a private proof-decline control. Record the actual old/public fallback separately if exercised, never invent a public refusal or repair XML. Observe reached earlier inventory/header work independently, including the successful endpoint checks that precede this decline. A second independent shell-gap or endpoint-interior negative may isolate its own earlier stop without requiring unrelated downstream work.

If a physical byte is scanned at more than one site or candidate, B records every actual visit. Keep per-site/per-invocation numeric observations sufficient to reconcile the aggregate, rather than assuming disjoint gaps or assigning their lengths. Zero-length gaps cost zero byte evaluations. Source-width growth is not free because element count is fixed. This correction changes the evidence contract only, with no new algorithm, Source operation, quota, resource allowance or release refusal.

## Consumer map

| Consumer | Existing callable/output | Required context and lifecycle |
|---|---|---|
| Native public | accept_all/reject_all -> Result<usize>, author methods(&str), date methods(start:&str,end:&str), id methods(i32), all at revision.rs:561-598 | Same staged resolver and scope semantics, actual counts, held/fresh values, save/reopen, repeat resolution0 |
| Main and related story renderer | resolve_revisions_with_note_publication -> Result<usize>, render_inner_with_namespaces -> Result<Vec<u8>> | Prepared authoritative bytes, actual same-container pair and old first errors, no note proof |
| Private ordinary source | resolve_story_xml(source:&[u8],resolution,scope) -> Result<(Vec<u8>,usize)> | Genuine donor main component and literal no-note source, actual4/0 counts, not a full-package claim |
| Observed leaves | resolve_story_xml_with_leaf_ranges(source,resolution,scope,leaves:&[Range<usize>]) -> Result<ResolvedStoryLeaves> through render_with_source_ranges | Actual qualified scalar roots inside removed and outside/retained paragraphs, disjoint output mappings |
| Publication roots | resolve_story_xml_with_publication_roots(source,resolution,scope,publication:i32,roots:&[Range<usize>]) -> Result<ResolvedStoryLeaves> | Existing positive root setup and selected parent restrictions unchanged, retained independent publication beside moved pair |
| Python | Document.accept_all(), reject_all(), accept/reject_revisions_by_author(author), accept/reject_revisions_in_date_range(start=...,end=...), accept/reject_revision_id(id), document.rs:17336-17389 | Existing usize-to-int return and errors, same literal no-note input and exact selectors, installed save/reopen final rider |
| CLI | revision accept/reject with existing mutually exclusive --id, --author, --start-date/--end-date or omitted all, main.rs:676-691 and commands.rs:1821 | Actual output count/file using -o and optional --json, independently inspect saved graph |
| WASM | Existing load/save preservation only | No new revision inspection/resolution method or payload, preserve resulting packages in final installed union |

All public signatures/defaults remain unchanged. No added None/clear/unit/numeric conversion contract. Group qualification uses current selector predicates and physical occurrences, not new public selection behavior. Nested/private renderer callers at comparison.rs:8396 and :30740 must retain their existing publication/leaf context. Partial selectors are preserved explicitly, not promoted to All.

## Dependency readiness

No formal dependency. F391 and F392 remain separate owners and no completion is presumed. Source overlap in revision.rs/comparison.rs requires Root's normal lease scheduling. This draft gives no claim or compiler grant. Root must approve the sole contract after independent review and authenticate the actual Base before implementation. F387 comparison source and F392 isolated carriers are untouched by drafting.

## Acceptance criteria

| ID | Input | Exact observation | Consumers/local evidence | Final rider |
|---|---|---|---|---|
| A1 | Genuine Word7c2b main component, both directions | Actual4 main revisions resolve, Accept retains destination paragraph/ref2, Reject source/ref1. Correct amber/cobalt/A/jade or amber/A/cobalt/jade, exact sentinel shells,0 move revisions/ranges, second resolution0 | Native component test word_paragraph_move_resolves_native_paired_endpoints. Actual fresh OLD/FIXED outcomes required | Word/native and full donor notes remain distinct |
| A2 | Independent literal no-note counterpart with different source/destination pPr, aliases and untouched raw neighbor | Public A/R Ok4, retained moved paragraph keeps its own shell, neighbors/opaque bytes unchanged, save/reopen, actual revisions0 and repeat0 | paragraph_move_keeps_the_retained_shell_and_neighbors | Installed Python/CLI and schema |
| A3 | All, matching/nonmatching authors/dates, id-only mark/content, complete duplicate-id occurrence selection | Full group applies only when all actual occurrences match. Partial group preserves exact prior behavior/error and pending endpoints. Counts physical, never marker/id count | paragraph_move_selection_keeps_incomplete_ranges_pending | Cross-consumer selector union |
| A4 | Missing/foreign/duplicate/crossed/name-mismatched endpoints, unrelated opaque/range boundary | No blanket skip or forced success, old first error unchanged where the old source refuses, incoming state unchanged on actual Err | paragraph_move_requires_unique_qualified_range_ownership | Namespace/schema imported corpus |
| A5 | Zero/one/many independent pairs, moved earlier/later, direct/block-control/cell/related placement | Same positive policy in admitted same-container contexts. No cross-cell/story/note/host pairing, no inline/block confusion | paragraph_move_uses_its_immediate_block_owner | All-story installed corpus |
| A6 | Table retained/removed, ordinary deleted mark, terminal mark and raw gaps near new pair | Existing merge/table/final-paragraph behavior and first errors remain, exact untouched source preserved | paragraph_move_does_not_skip_independent_boundaries | Existing structural resolution suite |
| A7 | Real scalar leaves and independent publication roots before, inside and after moved pair | Retained exact source owners/map offsets, removed leaves None, old invalid/crossing setup first errors, no duplicated namespace or Source proof | paragraph_move_transports_only_qualified_retained_leaves | Integrated textbox/Field composition |
| A8 | Whole genuine donor fresh public resolution, reached stages only | Preserve actual ReadPASS/AcceptErr history. After renderer repair record next actual first frontier, no automatic complete Ok8 claim or invented Reject. Keep note identities1/2 and full original eight-element obligation under F392 | Existing F392 donor qualifier, separately granted composition | F391/F392 full native identity/notes/producer acceptance |
| A9 | Actual failing selected malformed property beside affected move and unrelated held owner | Old first error and exact package/typed/held state after Err. Successful repeat no-op checked separately | paragraph_move_failure_is_atomic_before_publication | Installed/held lifetime union |
| A10 | Increasing unrelated paragraphs at R=0 and R=4, one/many independent pairs,1/8/64 selected wrappers per side at four endpoints, wide ancestor namespace scope, fixed-E/R/D/V/attribute raw padding0/8/256 and first-nonwhitespace stop | Actual precheck/inventory/child-edge/selection/namespace-loop counts, raw-byte predicate visits with multiplicity/short-circuit and index cardinalities match the stated storage and E+R*D+L+B+H work bounds. No R0 index allocations or V-sized occurrence record. Actual public counts4/18/130, complete selection, own-shell whole-paragraph retirement and repeat0 remain correct | paragraph_move_inventory_has_bounded_work, plus actual semantic/rendering assertions in existing root test carrier | Existing resource/RSS/timing acceptance, no waiver or quota change |

Q1306 maps separately to A1/A2 positive pairing and shell, A3 selection/count, A4/A6 old errors/opaque/table, A7 observed/publication, A8 owner-story boundary and A9/A10 lifetime/work. No part of the F392 donor obligation is silently discharged by a reduced no-note case.

## Test matrix

| Case | Combination | Wrong implementation rejected |
|---|---|---|
| M1 | Actual Word main XML and independent no-note, Accept and mirrored Reject | Note-only guess, blind expected Err, source-shell reuse |
| M2 | Range start inside p versus direct before p, end direct after p, distinct source/destination namespace/property metadata | Hardcoded native numeric ids or merging into the next paragraph |
| M3 | Complete All/author/date group, nonmatch, mark-only and content-only ids, repeated physical numeric id,64 wrappers per side at four endpoints | Equality grouping, deleting unselected markers, counts by unique id or constant four, V-sized persisted occurrence metadata |
| M4 | Missing/name mismatch/duplicate/crossing, foreign QName/local shadow and independent bookmark/PI | Skip all zero-width tokens or treat text/name alone as ownership |
| M5 | Zero/one/many pairs and block-control/cell, related normal owner, wrong row/inline context | Body-only copied policy or crossing owners |
| M6 | Retained table, fully removed table, ordinary ins/del marks and final paragraph | Global adjacency/last-paragraph guard removal |
| M7 | Nonempty before/retained/removed leaf vectors and genuine publication-root sibling | Empty-vector proof, wrong rebasing, publication-root setup bypass |
| M8 | First malformed selected envelope and untouched held neighbor, A/R/save/reopen | Error-order change or committing a partial candidate |

No Cartesian campaign is required. Representative different-parent and leaf/publication cases must genuinely reach the changed route. Unsupported grammar controls require the actual prior outcome, not arbitrary Err. Nested ranges and multi-paragraph-per-range are not new positive domain in this initial contract. Their bytes/old decisions remain unchanged and their omission is explicit.

## Test plan and proposed LOCAL gate

Regression is the single test gate. Add tests in the existing root-level cfg(test) test functions in revision.rs, using revision::<name> selectors and existing Native integration carrier modules only, no new binary or product file. Obtain an actual identified OLD semantic failure before source repair for the independent no-note and mirrored route. The actual donor Accept error is retained applicable historical evidence, not current candidate GREEN. A setup/compile failure stops dependent bodies. Assert exact source/target identities, actual catalogue/body/footer and successful current artifact join.

The planned local binary is the existing rdocx libtest, built once for a coherent batch with pinned Rust1.97.1, `cargo test -p rdocx --all-features --lib --no-run --locked --offline --jobs 2 --message-format=json`, RUST_MIN_STACK=8388608 and an exclusive future claimed-tree target /private/tmp/rdocx-s961-f404-target. These are future commands, not an execution grant or target query. Require actual successful build-finished, exact claimed manifest/lib/test-profile executable, copied hash, positive exact catalogue and actual selected body footers. The public no-note Document cases can live in that same existing test module. Only if a required genuine integration caller cannot be represented there, use the existing no-default integration_test artifact under a separate bounded grant, with no new test binary. F392's independent donor qualifier retains its own source/configuration/evidence epochs.

| Timing | Evidence | Required result |
|---|---|---|
| Tests first | A1/A2 actual OLD, A3/A4/A6 unchanged controls | Real main-render mismatch with reached first cause, honest unvisited later limits |
| Fixed local | A1-A7/A9/A10 focused regression bodies | Actual semantic success/old refusals, exact preserved source and leaf maps, restored passes |
| Sensitivity | Restore generic adjacency route, skip all boundaries, retain wrong shell, ignore counterpart selection, count range markers, omit observed-state initialization | Each plausible wrong implementation fails its named semantic assertion, not compilation. Exact restoration and affected GREEN |
| Scoped | F404-bound verify, changed-crate strict lint, fmt/prose/adapters/diff and independent working microscope | Actual applicable scoped results and zero defects/smells before prepare |
| Final integrated | Full Native, installed Python/CLI/typing/WASM preservation, schema, hash49, Word and resource/SemVer/full sprint review | Current integrated source and actual artifacts, no per-worker full/oracle repetition |

If a formal renderer-provider prefix is needed, recommend an explicitly approved genuine LOCAL gate: all A1-A7/A9/A10 focused renderer regressions and no-note full public A/R/save/reopen must pass, meaningful sensitivities restore GREEN, strict scoped checks pass, independent microscope is clean and source is integrated. A1's actual native main-component A/R count4 is additionally required. A8 records full donor composition at its actual reached boundary and preserves any next distinct note error for its own owner. This is renderer-only LOCAL, never full F392 or Word endpoint completion. No formal dependency or completion permission is created by this draft. Root must explicitly adopt that prefix contract before using it.

Actual Word Accept/Reject of a new output is final native evidence, separately authorized and version-bound. The existing Word7c2b observation already supplies genuine input/read facts and is not repeated to manufacture history. Preserve private author metadata and selected XML custody. No fixture binary is committed. Retain the native artifact externally and construct the no-note source as literal XML in an existing test carrier.

## HLD impact

- docs/hld/03-architecture.md: operation-local complete paragraph-move/range ownership and leaf/publication lifetime.
- docs/hld/04-opc-and-packaging.md: whole moved paragraph removal, retained shell/neighbor/namespace behavior, paired marker retirement and atomic publication.
- docs/hld/10-bindings-spec.md: unchanged APIs/selectors, physical counts and bounded positive resolution behavior across consumers.
- docs/hld/12-testing-strategy.md: genuine donor versus literal counterpart, first-frontier/no-note prefix and full-note/final evidence separation.
- docs/hld/14-development-backlog.md: implemented renderer support boundary and remaining F392/F391 acceptance separation.

## Risk routing

Matched canonical risk-routing rows: parser/serializer and XML relocation, shared multi-consumer semantics, grammar/scope/empty collections, external oracle, compatibility/ordering and bounded-work optimization. Mandatory readings include the cited packaging/source contracts, bindings selectors, PresentationML preservation conventions only as an unaffected family boundary, and differential-testing's provenance/composition rules. No PresentationML code or render/font behavior changes.

Extra final checks are schema/order and opaque roundtrip on affected Word outputs, installed Native/Python/CLI selector/destination agreement, actual version/action/source-bound Word observation, existing WASM package preservation and resource/SemVer union. Scoped work still requires meaningful local regression, first-error and leaf/publication controls. No public signature, new getter/binding, feature/dependency or release script is proposed, so no new API/stub/factory/publication flow is invented. An intentional new successful resolution remains a reported behavior change even with unchanged signatures.

## Hash harness

Expected unchanged49 entries. No baseline rerecording. Any actual output delta on a baseline blocks integration until independently explained and reviewed. The renderer correction is a labelled behavior change on previously failing owned move inputs, never a file move. Full hash acceptance runs once over the integrated sprint.

## Implementation checklist

- [x] Root resolves Q1306 choices and independent contract closure before approval.
- [x] Claim actual Base, source overlap lease and current source/applicability pins.
- [x] Freeze tests and genuine OLD semantic outcomes, without rewriting prior donor/setup failures.
- [x] Implement one qualified pair policy and both RenderState initializations, retain fallback merge/first errors.
- [x] Earn all focused A1-A7/A9/A10, actual A8 composition frontier and sensitivity/restoration.
- [x] Update all five HLD current-intent files under coordinated ownership.
- [x] Pass applicable scoped checks and independent working microscope through exact Source8 applicability and affected Source9 pass2.
- [x] Root consumes the refreshed validated handoff at68431352 and records the genuine renderer-only LOCAL provider checkpoint, retaining final rider and delivery debt.
- [x] Keep final Word/installed/schema/hash/resource/SemVer/full and F392 complete-donor debts explicit.

## Open questions

| ID | Scope | Recommendation | Status |
|---|---|---|---|
| Q-S961-INT-1306 | F404 A1-A10, F392 donor composition and F391 closed owner boundary | Adopt the finite complete paired whole-paragraph rule, current-scope completeness, exact retained shell and four-marker retirement above. Keep partial/unproved old policy and note-owner grammar separate. Permit renderer-only LOCAL only if its named genuine gate actually passes and is explicitly adopted | INT approved after independent full contract pass1 SHA99ecd1feb1b7ec23bed9a14857a7373600fd189f7c1c1320e6c780f1f590e983 reached zero defects, smells and nitpicks, under the standing recommendation ruling |

This sole draft records all proposed private operations and lifetimes, supported/excluded imported shapes, counts, error/lifecycle and evidence boundaries. It is not implementation, approval, runtime or provider completion. No new user question is issued during the granted --draft phase. Any newly established source contradiction returns to this same plan, without a second live plan or a blind runtime campaign.


## INT approval and genuine renderer LOCAL contract, 2026-11-29

Root adopts the finite paired whole-paragraph grammar, exact selected occurrences and four-marker retirement after the actual independent full pass1 reached zero defects, smells and nitpicks. The preceding draft-stage language describes the reviewed proposal. The sole plan is approved. Root explicitly selects the proposed genuine renderer-only LOCAL gate: actual A1-A7/A9/A10, main-component A/R count4, complete literal no-note public A/R/save/reopen, meaningful compiled sensitivities with exact restored GREEN, applicable scoped checks, clean independent working microscope and integrated source ancestry. A8 preserves the actual full donor frontier and every remaining F391/F392 obligation. It does not count an unexpected public Err as successful full-donor resolution. No provider completion, Source credit or full/F392 acceptance is inferred. Claim and implementation still require their normal recorded lifecycle and the two-writer/one-compiler schedule.

## Q1311 test carrier placement correction

Root verified that current revision.rs has root-level cfg(test) test functions and no tests module. Q-S961-INT-1311 corrects only the factual test carrier and selector wording. The approved implementation, source contract and all acceptance obligations remain unchanged. Existing closed functions provide the insertion boundary, with no new module or test binary.

## Q1322 and Q1323 amendment disposition

Root adopted the corrected scalar qualification record, no-endpoint early return and complete E/R/D/L/B/H resource contract on 2026-11-29 after independent affected contract pass3 reported zero defects, smells and nitpicks. Prior pass1/pass2 findings and supporting proposal wording retain their historical attribution. Actual source corrections, all fixed-body outcomes, real allocation/namespace/raw-byte counters and A10 vectors remain unperformed until separately qualified. No Source allowance, error-order exception or final rider is waived. Sourcebe8 and all original tests remain unchanged by this plan adoption.


INT test-gate adoption, 2026-11-29: Q1337 completes the already approved moved-earlier A5 discriminator using actual destination-before-source physical geometry and independent Accept/Reject output. Mirrored resolution over the moved-later fixture is insufficient. Preserve Source3 core and old8+A10, the other new acceptance controls and all original requirements. No product policy, Source authority or error changes are selected.


## Q-S961-INT-1344, F-X404 declined move grammar legacy outcomes

Actual Source5 remaining BODY2 stops101 at revision.rs:9206 after the missing-source-start Accept and Reject cases pass. The missing-source-end fixture declines the new paired proof but the existing renderer returns Ok with count4, contradicting the new blanket unwrap_err oracle. Root adopts a per-input, per-resolution legacy decision oracle derived from the unchanged renderer geometry, with independent literal output/count for admitted old behavior and exact owning errors for old refusal. Preserve proof-declined checks, endpoint/opaque preservation and every later grammar case. Do not change production merely to force the new uniform refusal assumption. The existing S96.1 F-X404 story owns this finding.


## Q-S961-INT-1345, F-X404 special note direct renderer baseline

Actual Source5 remaining BODY3 reaches revision.rs:9741 after positive main/block/table/control/note/textbox owners and different-owner refusals pass, then the synthetic special separator-note direct resolver returns the old paragraph adjacency error where the new test expected unchanged success. Root adopts an independently derived special-note exclusion discriminator at the actual intended public/direct boundary. Preserve special-note exclusion from new paired ownership and the existing direct renderer decision. Do not promote special notes to normal owners or replace a real owning error with a fabricated zero-count success. The existing S96.1 F-X404 story owns this finding.


## Q-S961-INT-1346, F-X404 whole donor relationship hash setup

Actual Source5 remaining BODY8 and BODY9 stop101 at revision.rs:10456 and10805 on get_part(name).unwrap in the three-member private hash setup. OpcPackage ingestion stores relationship XML in its relationship representation and deliberately excludes .rels from its parts map at oxml-opc/src/package.rs:758. Root adopts exact raw donor ZIP member hash qualification for all three already authorized private XML inputs, followed by unchanged typed relationship/reference checks. Keep the frozen whole donor hash, size, all three expected hashes and Native composition expectations. No additional donor member inspection or new oracle is authorized by this correction. Native Accept/Reject frontiers remain unvisited. The existing S96.1 F-X404 story owns this finding.


## Q-S961-INT-1351, F-X404 foreign payload census namespace

Actual Source6 affected BODY1 passes every explicit grammar/legacy decision and qualified alias case, then fails at revision.rs:9408 with two foreign keep elements versus one. The new default-shadow payload census matches every non-Word keep, including the independently retained x:keep sentinel in amber. Root adopts an actual expanded-name census of only the selected source/destination-default payload, while separately requiring the unrelated sentinel to remain exact once. Preserve both payloads, their scope/bytes/comments/PI, count4, production and all prior grammar expectations. Do not delete the sentinel or merely change the global count to two. The existing S96.1 F-X404 story owns this finding.


## Q-S961-INT-1353, F-X404 Native guard row input forms

The first Source7 strict-check launcher stops before any Cargo command because its Native24 check assumes every row has structured bytes and sha256 fields. The frozen inventory has existing SHA-string rows and one structured Source7 row. Root adopts explicit authentication of both actual input forms, retaining the primary tracked7123 and config30 checks and exact source contents. Preserve the failed setup and immutable source packet. No source, test, guard coverage or pass criterion is relaxed, and no formatting or lint result follows the stopped launcher. The existing S96.1 F-X404 story owns this operational finding.


## Q-S961-INT-1355, F-X404 singleton Range test containers

Actual Source7 formatting passes and changed-crate strict lint stops101 on four single_range_in_vec_init diagnostics at revision.rs:10234,10251,10270,10402. These tests intentionally pass one Range value, including the invalid empty 0..0 range, rather than a sequence of scalar indices. Root adopts equivalent one-item iterator collection for the two Vec values and slice::from_ref for the two borrowed arguments. Preserve every exact range bound, container cardinality, invalid-setup Result and downstream assertion. Do not apply scalar-collection or empty-array suggestions, suppress the lint or change production. Preserve the failed strict epoch. Different affected review, fresh strict checks and affected local cases remain required. The existing S96.1 F-X404 story owns this source finding.


## Q-S961-INT-1362, F-X404 test child wait coverage

Independent sensitivity protocol pass1 D1 finds that the proposed child launcher starts the compiler or test, then writes its started receipt outside wait protection. A write failure could enter source restoration while that child still reads the source. Root adopts complete wait coverage from successful child creation through every subsequent recording operation and exit, preserving actual child completion before restoration. Do not overwrite unknown source or infer test success. The unexecuted old protocol remains immutable and needs different affected reassessment after correction. The existing S96.1 F-X404 story owns this finding.


## Q-S961-INT-1363, F-X404 share final restored test compilation

Independent sensitivity protocol pass1 S1 finds that six per-variant restored GOOD builds repeat the same unchanged compilation for four unique selectors. Root adopts exact known-source restoration after each of six independently granted variants and a manually read causal disposition for each, followed by one separately granted fresh restored GOOD artifact running all four exact catalogues and bodies. Bind all six restoration, precondition and disposition records before that final cohort. Preserve every named semantic assertion, current source/configuration guard and final acceptance requirement. No source restoration or affected GREEN gate is waived. The existing S96.1 F-X404 story owns this finding.


## Root implementation review and scoped readiness

Full cumulative independent working pass1 0df0a0dcd32a0175815a23bc3821dc9fb37a0c38acb5415fab80b2ba1e0e5202 records zero defects, smells and nitpicks on exact Source8 cefdda328fa76b6f7f57eaa55bc984ae640fcb0e58a5c2e080451008dd8c5f32 and five owned HLD hunks. All six meaningful compiled variants retain their actual first causes and exact source restorations. One fresh restored artifact passes all nine LIB/catalogue/body children across four affected selectors. Applicable earlier native and Source8 strict checks retain their actual epochs. Root owns the coordinated current HLD updates. Normal prepare, integration and genuine renderer-only LOCAL checkpoint remain pending. Actual A8 whole-donor terminal failures remain Q1352/F406 and F392 debt, not full-donor success. Every final oracle, installed, schema, immutable hash and resource rider remains required.


## Q-S961-INT-1368, F-X404 Private Word fixture tests need explicit selection

INT preflight finds that all four private Word tests at revision.rs:7987,8193,10581,10939 are ordinary nonignored tests that require external F404_WORD inputs. The ordinary all-test CI entry at ci.yml:407 supplies neither private fixture. Root adopts explicit ignored external-fixture markers for these four cases and mandatory exact --ignored local execution, with missing input still an error. Keep both main-component LOCAL successes required, record both whole-donor frontiers honestly and require their eventual full success through F406/F392. Preserve every test body, input hash, expected graph and production byte. Prove the cold ordinary selection previously fails without private inputs, then excludes exactly these four while explicit main-component execution actually passes. Default omission never supplies native or LOCAL credit. Requalify the changed carrier and update the prepared handoff before integration, without committing private documents. The existing S96.1 F-X404 story owns this finding.


## Q1368 affected qualification and reprepare readiness

Current Source9 81f4e24a92bdedeaf259f5a3ec6e3f0214d4c59614e5d1c4cd3a19db0d4c3b04 adds only four external-fixture ignore annotations. Exact inverse restores Source8 and all production, test bodies, fixture hashes and expectations. The actual old cold default run catalogued all four cases and failed all four at missing input, establishing the CI carrier defect without product RED. The fresh fixed build, four exact catalogues, cold default body and two explicit private main bodies all pass, eight actual children. Default selection is exactly0 passed/0 failed/4 ignored and provides no LOCAL evidence. Each exact main --ignored branch really passes1/0/0, count4, retained ref2/1, own shell/section/sentinels, zero revisions/ranges and repeat0.

Full Source8 working review remains applicable to unchanged implementation and synthetic controls. Different affected working pass2 98d07b5669b846796bf2f0ee6e1322e82a67c37acb76c0fe8a7756b5e3eab53a is zero defects, smells and nitpicks on Source9 and actual selection evidence. Existing Source8 strict, semantic and six sensitivity epochs remain explicit rather than relabeled. The four private selectors must always use --ignored with their required exact input for qualification. The two whole-donor selectors additionally still need their actual successful F406/F392 resolution at the named later boundary. No skip becomes success and no private input enters Git. Normal metadata reconciliation and a newly validated Source9 handoff are required before integration.


## Root genuine renderer LOCAL provider completion

Root integrates exact qualified Source9 at68431352 from behavior Head17816163, consumes refreshed handoff2c707ada and preserves current provider source and HLD. The only conflict was the two-line readiness checklist, reconciled to the exact prepared plan without changing its contract. Integrated revision bytes equal81f4e24a and no worker crate changed after Head. Original integration-custody1 caller applicability remains exact for current Root provider inputs. Actual scoped regressions, A1-A7/A9/A10, six meaningful compiled sensitivities, restored GOOD, full pass1 and affected Source9 pass2 qualify the explicitly approved genuine renderer-only LOCAL. Reviewed-state policy passes256 tests with2 skipped in79.101 seconds.

Root now records provider implementation completion and done execution cells to unblock the formal F406 edge. The plan stays approved. Actual A8 whole-donor failures remain F406/F392 debt, alongside all installed, Word/schema/native, hash49/seven samples, Source/resource/F286, package/WASM/CI/SemVer/full gates and final delivery. No AS_BUILT or SPRINT_TRACKER completion, full-donor success or final acceptance is claimed. F406 must record this integrated source and F391 as actual Base ancestors.
