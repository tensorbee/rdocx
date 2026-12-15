# F-X339, Evaluate loop variables inside notes and comments of a template range

**Status**: completed
**Sprint**: S96.2
**Size**: S
**Depends on**: F-X329, F-X331, F-X333, F-X341
**Test gate**: regression

Revision2 drafted by Codex agent `/root/contract_334` in a separate normal design phase after completed pass1. The INT adopts it as the canonical draft after reading its HANDOVER and full candidate. The private drafting phase wrote no prototype, product source, Cargo run, canonical plan, status or commit. This adoption changes documentation only. The additional dependency edges above are proposed for approval-time HLD14 alignment. See the current dependency readiness below. The registered size is retained, without retaining revision 1's unsupported line-count estimate.

Revision3 is the current normal design reconciliation by Codex under the INT's exclusive canonical write lease. The INT adopts the finite simple-route cycle/tie rule and selected current provider contracts under the standing user ruling. This changes the sole draft and its existing progress checkpoint only. Revision2 custody, prototype attribution and ended review evidence remain historical. No product code, prototype, runtime evidence, approval or status changes accompany revision3.

## Evidence and revision boundary

The revision2 custody root `R2/` is `~/rdocx-temp-custody-20261112/s961-f339-design-1/codex-revision2-draft/`. `R2/INPUT-PINS.json` records the historical drafting read identities. These retained provider snapshots are historical inputs, not current provider approvals. Current sole provider contracts remain `.claude/plans/F-X333-design.md`, `.claude/plans/F-X353-design.md` and `.claude/plans/F-X341-design.md`, with their stated qualification requirements. Custody revision 1 is `~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md`, SHA256 `95b872d065993be703973ed642d9511fbedd569b80fbd1c6b28ba331d35191f1`. That folder has no HANDOVER. Its original partial report remains unchanged. The completed independent pass 1 is canonical `.claude/reviews/F-X339-design-contract-pass-1.md`, SHA256 `fc076e10b9ff82a029000dfb1cac503dbe08ccf3dc234f30a021590851d7dea2`: 2 defects, 1 smell and 5 nitpicks remain until revised-source evidence and independent review close them. This draft addresses their contract, not their execution status.

The revision 3 draft pinned F-X341 revision 2 at `6053535ed977fd66d6a7cdf5b1833607aceae1e111d44cb252da4e8f02523040`, copied read-only to `R2/F341_current_revision2.pinned.md`. It supersedes the older `aec71446` research pin. F-X331 has actual integrated source `71b2cb7d` and LOCAL provider completion checkpoint `891151dac2a92dbace0c6641192fa4652d2ef3f8`. Historical Native read pins for revision 3 are template `c7f44c27849190f0c1eb5774b01c2fc246eed43030f09e8fbfb8ec370f532509`, document `b128429f7dfafbcf39b737f9dff8aa1fb1cc31527ae30928d07596bcf6efe136` and field `9535e0df39615c09f6d47f2e4c1e2fdc09021b3fa78ae0abfe51563ac6be9dc0`. They are read identities, not actual F339 prototype qualification, and preserve F-X320 and the independently reviewed F331 escaped/Unicode/positional-slot fixes. Do not apply old full document `5b8af2cb` or old defective F331 field `d661d72e` over them.

F-X353 and F-X333 were still unapproved when revision 3 recorded these read pins. Their canonical plans superseded the allocation-event experiment retained in `R2/F353_current_working_progress.pinned.md`. Historical provider read pins are F333 `f4a22bb990f3ad61e5f2f66dcd00f4a28d38614b1ee4383a37168404283e13de` and F353 `f26e5cc32713449f5f372f9a4d12346048759d89a450605897eef8f1f2662ff0`. That F353 draft selected seven added public Rust callables: `bookmark_reference_instruction_target`, `bookmark_reference_edits`, `compose_sources_with_retained_note_fields`, `rewrite_reference_source`, `enter_template_story`, `source_notes_with_producer_metadata` and `repeat_source_with_work_outcome`. The separate existing `capture_element` generic signature change is not an eighth addition. The pins describe the historical selection. The integrated revisions below determine the available APIs and executed qualification. F339 consumes actual provider Source and Field lineage through the selected Native paths. Its context trace grants no input, credit, producer authority or allowance. Historical R2 experiments remain evidence of their own snapshots only. F333 revision4 remains rejected historical evidence, not a provider.

The historical record names `R2/RETAINED-49-OBSERVATIONS.json` for the original 32 N observations and the later 17 reconstructed observations. The file and its three recorded Git objects are absent from the available local custody and reachable history. Original custody logs have 32 records, with the first prefixed by libtest text. The later 49-record carrier is `e69b4551`, with Base producer `1889da30` and rejected revision 1 composition producer `07ec3fbd`. Both caught-and-reported processes exited 0 despite D1/D2 outcomes. They are not revision 2 GREEN. Original G16 and other deleted-carrier observations remain attributed to the original reviewer, not newly reconstructed or executed here.

## Problem

Revision 1 assigns every newly allocated note the importing copy's bound scopes, then extends them from one global last-reference loop-name map for its origin note. The global map conflates different references and derives remaining names by slicing with `scopes.len()`. A physical copy can consequently inherit another reference's deferral, and an outside-loop reference can lose ordinary root missing-path refusal. G1/G1c, G2/G2r and historical G16 demonstrate D1. Existing successful G5/G5b renders change saved values, contradicting revision 1's compatibility claims, which is D2.

At the revision 3 read pin the owners were `TemplateProgram` and its checked child programs at `crates/rdocx/src/template.rs:40-72`. `ExecutedBlock::Repeat` at line 216 currently has only source range and copies. Replay imports at line2035, using the actual `NoteCopy` tuple alias at line30. The generic importer appends a normal-note tuple at `crates/rdocx/src/field.rs:6288`, deduplicates source notes per import at line6195, and discovers transitive references at line6299. It scans selected copied-comment dependencies at lines6179-6187. Header/footer allocation tuples use zero IDs at line6611 and are not normal notes. The original-note inventory uses actual kind, part, ID and owner at `crates/rdocx/src/document.rs:55587`, filtering `NoteType::Normal`.

At that same read pin, the note allocation drain at template line2951 precedes copied-story collection at line3071 and formatter assignment at line3167. Header replay can append more allocations. Revision3 must drain every producer before final binding and callbacks. This is an unverified composition obligation, not a new reproduced finding. The existing generic seen-note set alone does not prove termination of template-driven recursive structural production.

## Spec reference

- `docs/hld/10-bindings-spec.md`, grammar 1 template paragraph around lines 2908-2948: lexical loop variables, implicit item properties, physical owners, missing-path atomicity, formatter carrier and Python grammar selection.
- `docs/hld/04-opc-and-packaging.md`, versioned template expansion and scoped publication: authoritative source lineage, copied companion identity and retained note policy established by F-X329/F-X331.
- `docs/hld/14-development-backlog.md:9645-9653`, F-X339 intake, with the comments promise explicitly disposed by adopted Q-F339-1 rather than silently implemented as a new owner.
- Current F-X341 revision 2, Approaches 1 to 3 and A11/A12: disappeared-header publication skip, unnamed tagged-part removal and retirement of only redundant main-part story relationships.
- Actual F-X331 approved provider contract and checkpoint, plus future independently approved F353/F333 contracts. Their rejected and experimental candidates supply research only.

## Approach

### 1. Keep original preparation separate from actual copy preparation

There are two operation-local policies, never one origin-note scope map:

1. A retained original normal note selects one concrete source-reference anchor. A direct reference outside every lexical For chain has depth zero and selects root evaluation, whether it occurs before or after ranges. With no source reference anywhere, ordinary root preparation remains. An original whose references are all inside loops gets only its selected anchor's deferred names. It is not assumed unreferenced after expansion.
2. Each actual allocated normal note gets the bound scopes of its own real import and the remaining deeper For sites of its own actual reference provenance. `note_origins` chooses its parsed original AST only. It never supplies another copy's scopes or remaining names.

There is no origin-note multimap that later supplies all copies, no union of loop names, no last-reference overwrite and no blanket refusal because references differ. A retained-original winner map is permitted only for the original-owner preparation in point 1.

### 2. Concrete reference-site and transfer data

Use private concrete data in the existing files, with no public API, module, trait, generic parameter or persistent Document state. Preserve the existing tuple:

```rust
type NoteCopy = (StoryKind, String, i32, String, i32);
// kind, actual source part, actual old ID, actual destination part, actual new ID
```

The proposed additional data have these exact responsibilities:

| Data | Contents and authority |
|---|---|
| Reference site | Existing program-root ordinal, checked item/child path, physical alias index, qualified reference occurrence and canonical physical source order. Includes the actual target kind/part/ID read from that current source |
| For site | Parsed For node's program/child path and lexical name. Identity is structural, not just a string. Repeated names remain distinct and ordered |
| Reference context | Actual bound `Vec<Scope<'data>>`, ordered remaining For sites, winning concrete reference route and its comparison rank |
| Import trace | One real repeat-copy invocation's bound scopes, checked reference provenance, actual dependency edges and actual NoteCopy tuples. It borrows actual Source authority during the import without owning a provider frame, grant or credit authority |
| Pending note context | Keyed by actual destination `(kind, part, new_id)`, with the one resolved context and AST origin. Consumed once when that physical owner is bound |

`ExecutedBlock::Repeat` records a bound scope vector parallel to every emitted copy, with explicit equal-length checks. Static remaining sites are obtained from the selected For's body: that For and its ancestors are already bound, and only deeper For nodes remain. Conditions add no scope. Child table/row/cell/text-box paths inherit the enclosing lexical path. Never infer remaining depth by slicing a global name list with a runtime Scope count.

Proposed private code contracts, not compiled or currently callable:

```rust
type NoteKey = (StoryKind, String, i32);
type ReferenceSiteKey = (usize, Vec<usize>, usize, usize, usize);
// root, checked child path, item, physical alias, qualified occurrence

struct TemplateForSite {
    root: usize,
    child_path: Vec<usize>,
    block_path: Vec<usize>,
    name: String,
}

struct TemplateNoteContext<'data> {
    bound: Vec<Scope<'data>>,
    remaining: Vec<TemplateForSite>,
    reference_route: Vec<ReferenceSiteKey>,
}

fn collect_note_reference_sites(
    program: &ParsedProgram<'_>,
) -> Result<Vec<TemplateNoteReferenceSite>>;

fn resolve_note_import_contexts<'data>(
    copies: &[NoteCopy],
    trace: &TemplateNoteImportTrace<'data>,
) -> Result<HashMap<NoteKey, TemplateNoteContext<'data>>>;

fn drain_template_allocations<'data>(
    candidate: &mut Document,
    programs: &[ParsedProgram<'_>],
    work: &mut TemplateExpansionWork<'data>,
    pending_drawings: &mut HashSet<u32>,
    evaluation: &mut TemplateEvaluation<'data, '_>,
) -> Result<()>;
```

`TemplateNoteReferenceSite` holds the reference-site table fields above, including structural For sites and qualified current target. `TemplateNoteImportTrace` owns the current import's bound scopes, checked reference provenance, actual dependency edges and tuple records. It borrows authoritative Sources only during the existing import path. Afterwards it retains checked context/provenance keys, never a provider frame, grant, producer token or reconstructed Source. The concrete `TemplateExpansionWork` groups the existing allocation cursor, origin maps, bindings and structural edits with the new pending note contexts, staged note edits and copied-story cursor. Those are actual operation state used across collection, draining and final binding, not a forwarding wrapper or generic extension point. Source authority remains in the existing operation/lineage, separate from these keys. Final field names may be shortened without changing the data contract. No new public or crate-external symbol is promised, and no absent internal helper is called a semantic RED.

Scan qualified Word note elements and Word `id` attributes. Record every occurrence before identity deduplication. Do not make the general `fragment_note_references` helper return a new public shape or break its identity-unique callers. Namespace-closing wrappers may be used for reading, but their rewritten offsets are not offsets in authoritative source bytes. Match by checked source topology and qualified occurrence, with physical source order retained independently. Choice/Fallback text-box aliases have distinct physical occurrences and one checked lexical owner. Preserve and verify both rewrites.

### 3. Join to actual allocations, including copied dependencies

Place the template-specific trace in the existing template branch of the importer and wrapper. The proposed shipping edit list remains `template.rs`, `document.rs` and a narrow template-only observation path in existing `field.rs`, plus the existing integration entrypoint. No new shipping file or lower public callable is needed.

One import owns one finite reference multigraph. Its normal-note vertices use actual current `NoteKey` values `(kind, source_part, id)`. A virtual import root represents the actual checked selected fragment. Every qualified physical reference occurrence contributes a distinct edge before identity deduplication. Each edge retains its ordered structural remaining For sites and canonical `ReferenceSiteKey`. Its nonnegative weight is the number of those sites. Numeric ID alone, AST origin alone and a loop-name union are never graph identity.

At `template_import_repeated_blocks`, establish the current import's bound scopes and checked selected reference sites. Observe occurrences in the actual selected fragment, each actual resolved normal-note Source and the actual selected copied-comment dependency source. Preserve the existing `fragment_note_references` helper's unique identity result and generic callers. The template observation precedes both that helper's occurrence deduplication and the importer's `seen_notes` scheduling deduplication. Resolve actual target parts through the existing dependency resolver. Match qualified occurrences through checked topology, never rewritten wrapper offsets or raw-byte equality.

Existing actual Source owners determine lifetime and authority. A template observation failure must not replace an actual old importer error. Pending correspondence metadata is selected only after the underlying old operation succeeds, subject to the current F333/F353 error frontiers. Drop partial observations on import failure and all retained operation-local state on render failure or completion. No trace contains a new Source grant or changes the selected provider completion protocol.

Register the complete actual `NoteCopy` batch before resolving any destination context. Join the actual current `(kind, source_part, old_id)` to `(kind, destination_part, new_id)`. Preserve a separate AST-origin association for parsing. An outer import may already have renamed the current source ID. Header/footer zero-ID tuples enter the story queue only. Every actual normal-note destination requires one resolved context. Missing correspondence cannot authorize origin-root replay, a successful Unknown fallback or exclusion of a supported input.

Comments remain opaque and add no For site or callback owner. An allocated comment dependency inherits the checked lexical context of its actual importing comment anchor, followed by its qualified dependency occurrence. Multiple physical anchors remain separate candidate routes until selection. Do not use comment-part ordering or comment identity deduplication to choose their winner. Original comment dependencies enter original-note preparation at ordinary root context. If an actual selected comment dependency has no supported anchor correspondence, qualify that existing input path before assigning a context. Do not invent one from text equality. Use the following checked anchor and definition join in the actual importer.

Capture each physical anchor when the actual selected owner is scanned,
before `body_identity_values` reduces marker groups to its comment ID
schedule. Classify the Word-qualified start, end and reference events
and use the old accepted range or reference pairing. One admitted
split anchor contributes one occurrence, not three. Distinct physical
anchors, including admitted aliases, retain separate site identities.
Keep the actual source part, owner, checked structural item path and
remaining For sites from that selected occurrence. A note that owns
an anchor joins to that actual normal-note vertex. A selected header
root uses its own root scope.

The early combined selection at `crates/rdocx/src/field.rs:6935`
continues to supply the old parser, dependency schedule and error
order. Do not attribute its flattened note list to an anchor. Bind
template-only observations to the checked per-owner dependency
traversal at `:14222`. This traversal reads actual selected sources
at `:14320` and resolves selected Comment definition owners at
`:14436` through the exact owning relationship, current storage,
owner inventory and definition ID. At each reached comment or
reply owner scan the qualified note-reference occurrences before
`fragment_note_references` deduplicates them at `:14859` and before
the selected-owner traversal deduplicates the note schedule.
Retain occurrence coordinates as qualified node ordinals inside
that checked owner. The later feature context is taken from the
join, while the early and late import paths keep their old selected
owners and allocation order.

For each physical anchor seed, follow the actual selected reply
links from `crates/rdocx/src/comments.rs:3049` using the existing
paragraph-ID and parent-paragraph-ID rule. Preserve the seed's
individual reachable definitions before the old included-ID set
unions them. A reply can inherit more than one anchor candidate.
Continue to process its owner once for the existing allocation
schedule, and join each actual note occurrence on that owner to
every proved seed that reaches it. Retain the anchor order,
selected reply path and the qualified note occurrence in the
route key. An unrelated definition, duplicate metadata event or
foreign same-local-name node supplies no new edge. Run the normal
note dependency resolver and join the actual returned Source
part and eventual copy tuple. Defer newly found correspondence
errors until the existing importer has succeeded. No extra
comment serialization or Source materialization is needed to
produce the observation.

A concrete proposed comment-dependency fixture has two plain body range items, no body scalar, comment text `comment {{ item }}` and one qualified reference from that comment to normal note `{{ item }}`. With root item ROOT, the calculated expectation is three verbatim comments and three normal-note scalar callbacks: original ROOT, allocated one and two. With root item absent, the original opaque-comment reference requires ordinary root refusal and zero callbacks. Admission, dependency copying and these values remain unverified. First prove that the fixture enters the existing supported source path, and keep actual schema/native qualification distinct from parser acceptance. A nested note/endnote containing a copied comment preserves literal comment text without adding a Comment callback location.

Add an A21 multiple-anchor discriminator after the single-anchor
case reaches the actual dependency producer. In one outer import,
put distinct admitted comment anchors in equal-depth left and right
For sites. The left comment's actual selected reply and the right
comment's own definition both reference the same normal note.
Give the note two scalars, `left` and `right`, with root values
`ROOT-L` and `ROOT-R` and child values `L1` and `R1`. The outer
intermediate note sees empty and `ROOT-R` in left-first order, and
`ROOT-L` and empty in right-first order. The visible child notes
use `L1` and `ROOT-R`, and `ROOT-L` and `R1`, respectively.
Reverse the physical anchors independently of comment definition
order and keep both dependency edges for the one allocation per
import. The proposed original retains `ROOT-L` and `ROOT-R`.
If the actual importer reaches this four-note topology, eight note
scalars are counted. Assert the real tuples, physical callback
locations, exact scalar values, literal parent and reply text,
actual owners on reopen and no comment callbacks. A plain direct
reference control exposes the minimum-depth rule independently.
These expectations remain unverified until the actual selected
reply, reference and allocation paths are observed.

An original checked header/footer runs its own program in root scope. A copied header/footer also starts at root, then its own For binds its own variables. Do not give its notes a body's `group` stack merely because the body caused that header part to be copied. Note allocations caused by the header's own repeat are a separate real import with that header's actual bound scopes.

### 4. Closest remaining context and deterministic ties

Inside one import, several actual references may map to one allocated note. Select the simple concrete reference route with minimum total remaining For depth, followed by the lexicographically earliest complete physical `ReferenceSiteKey` sequence. A simple route contains no repeated actual `NoteKey`. Preserve every structural For identity along that route, including repeated names. This selects one reference context without merging sibling contexts.

For each target, compute minimum nonnegative remaining depth to that target in the actual import graph. Use a concrete reverse-edge distance pass with an optional finite distance per vertex: initialize only the target to zero, repeatedly settle the unsettled vertex with smallest known distance, and relax its incoming edges with checked addition. Stable checked vertex order breaks equal-distance processing ties without deciding the later route tie. Each vertex settles at most once. Unreachable vertices retain no distance. Keep only tight edges whose weight plus the destination distance equals the current vertex distance. Starting from the import root, inspect outgoing tight edges in physical `ReferenceSiteKey` order. Select the first edge whose destination can still reach the target in the tight graph without using a previously visited vertex. Repeat until the target is reached. Reachability uses an explicit visited set. This selects a finite simple minimum-depth route and prevents a zero-depth cycle from generating an infinite sequence of lexicographically earlier walks. A route to a reachable target has at most the graph's distinct normal-note vertices. Unreachable distance is not an arithmetic sentinel to add to an edge weight. Check actual finite distance/count arithmetic and metadata growth under the existing operation discipline.

A direct zero-remaining reference beats every deeper reference, regardless of its later physical position. Equal-depth fan-in compares complete source routes, including their importing prefix. Do not choose by queue arrival, HashMap iteration or a globally stored predecessor. Positive-depth cycles cannot improve minimum depth. Zero-depth cycles add no scope and are resolved by the simple-route rule. Scope construction concatenates the selected edges' remaining structural For sites in route order after the actual import's bound scopes.

Original owners apply the same rule using complete lexical For chains rather than an import-relative remainder. An actual outside-loop root reference has zero depth. Original normal-note components unreachable from any checked root or original-comment entry retain ordinary root preparation, including cyclic orphan components. Do not scan unused package parts into additional template owners.

This is the INT's selected proposed algorithm, not prototype or runtime evidence. It replaces the unproved fixed relaxation bound. Collecting the graph once does not imply that resolution visits each edge once overall. Measure actual distance and reachability traversals, temporary storage and queue work. Do not assert an asymptotic, timing or resource acceptance before qualification, introduce a new budget, or turn an algorithm failure into a supported-input refusal.

Required A16/A17/A21 discriminators include equal-depth fan-in with shared dependency sites and different importing prefixes, a later direct zero-depth reference, a zero-depth strongly connected component whose earliest edge cannot reach the target after excluding visited vertices but whose later exit can, positive-depth cycles, repeated variable names, reversed physical tie order and unreachable cyclic originals. All are unverified. Their exact actual source/tuple traces, output/count assertions and negative controls are required before execution closure.

### 5. Deferred originals and retained intermediate notes are rendered, counted and formatted

Append deferred Scopes only for the chosen remaining For sites, in lexical order. The existing `deferred_expression` rule at template line1235 distinguishes a named deferred variable, an unavailable implicit property and an available nondeferred root/outer property. Preserve that distinction, including repeated names and invalid known intermediate types. Do not blanket-defer every unknown expression in an active copy.

When an emitted retained note scalar is deferred, prepare an empty scalar entry before the grammar-specific resolution branches. Do not skip it. The existing mutable `MailMergeFormattedText` carrier reaches the formatter with empty text, may be changed by that callback, and contributes one occurrence to the count. There is no new formatter return type or location. A scalar in an un-emitted block contributes nothing. Original notes and intermediate copies stay in the package under Q-F339-2. Both are formatted and counted under Q-F339-3, even when no final visible reference reaches them.

The following are calculated expected results for fully specified extra fixtures, **not executions**. All ordinary body paragraphs are plain, with no scalar tags, and the only normal note initially has ID2. The note has two scalar tags unless stated. No other notes or headers exist.

| Fixture | Exact proposed note values and callback/count contract |
|---|---|
| G16-direct, groups A with a1/a2 and B with b1, direct outer and inner references, note `{{ group.name }}/{{ item }}`, root item ROOT | IDs2..7 in allocation order: `/ROOT`, `A/ROOT`, `A/a1`, `A/a2`, `B/ROOT`, `B/b1`. Twelve note scalar callbacks, including two for original ID2. Direct outer references survive and must not get inner deferral |
| G16-direct with root item absent | Active outer copy has no remaining inner scope and refuses ordinary missing item before any callback or publication. The original's own deferred preparation does not authorize hiding that active error |
| Same import, deeper reference first versus direct first, A/a1 and B/b1 | In either order the empty-remaining direct candidate wins. Five normal notes, ten note scalar callbacks, original `/ROOT`, outer A/ROOT and B/ROOT, inner A/a1 and B/b1. Only authored reference order changes |
| Sibling tie, one outer group, left item L and right node R, note `{{ item }}/{{ node }}`, root RI/RN | Left-first: original and outer orphan `/RN`, visible left `L/RN`, visible right `RI/R`. Four normal notes and eight callbacks. Payloads in note order: empty/RN, empty/RN, L/RN, RI/R |
| The same sibling fixture with right first | Original and orphan `RI/`, visible right `RI/R`, visible left `L/RN`. Still eight callbacks. Payloads: RI/empty, RI/empty, RI/R, L/RN. This intentional retained-orphan/tie effect is disclosed, not hidden by a union |
| One loop with zero items and note `{{ itme }}` | Retained original has an emitted empty scalar, one callback/count. With an active copy and no deeper deferral, the typo refuses atomically with zero callbacks. Nondeferred root properties still resolve |

Original N1 retains its calculated two body scalars plus original and two copied note scalars, count5. N5 retains its historical expected count15, including original and outer intermediate note callbacks. The rebuilt N1 and N5 cases exercise these value and count invariants on the current candidate. The original 32-case report retains its historical attribution.

### 6. Common structural drain, late headers and checked publication

Replace the one-time note drain with a common operation-local drain used after every structural producer. Preserve discovery/allocation order, tuple identity and existing first-copy/bookmark policy. The work phases are:

1. Prepare current checked sources after normalization and original raw-scalar refresh, preserving original callback locations. Build reference descriptors and original winners before original note evaluation. Validate all root paths/numbering as the existing flow requires.
2. Evaluate roots without a formatter. Record real Repeat scopes. Replay root structural programs in the existing order. Each import supplies its complete trace and contexts. Register batches before replaying any allocated normal note.
3. Use append-only allocation and copied-story work cursors. After each actual import, register its complete new tuple batch before replaying any destination. Resolve normal notes in actual allocation order using current kind/part/ID and their consumed-once destination context. Evaluate each original AST in its own bound-plus-remaining context. Further imports append work. Keep normal-note structural edits staged so later imports still read checked unexpanded topology for reference correspondence.
4. Publish the body and header/footer structural edits needed to discover actual current copied-story owners. Preserve F341's disappeared-header/footer exception exactly, not for normal notes. Process each new copied story in its own root context. Complete its new tuple batch and drain resulting normal notes before advancing the copied-story cursor. Continue until neither queue has unprocessed work. Never freeze the first story-origin set or allocation-vector length as the complete producer inventory.
5. Publish staged normal-note structural edits using reacquired actual identity/owner mappings and authoritative Sources. Appended notes may move byte ranges, so saved offsets are not write authority. Build and validate the complete expanded owner/execution correspondence before assigning the user formatter. Check all contexts consumed, bindings complete and physical owner/item/child correspondence, without invoking callbacks or reserving the same work twice.
6. Assign the formatter once and format in existing final physical owner/scalar order. The final formatter pass does not admit structural imports. Preserve original paragraph location and `TemplateFormatContext.path/occurrence`. Finish through the existing staged validation/reopen and document commit. Drop every operation-local context, graph and trace on failure or completion.

For normal-note owner correspondence on all routes, bind the actual
original normal-note `(kind, part, note ID)` and checked AST origin.
Before replaying a copy, use the real source and destination allocation
tuples and reacquire each current normal owner at
`crates/rdocx/src/template.rs:4774` and `:4785`. Validate the
unexpanded checked owner topology, including item/child kinds,
physical alias correspondence and the original AST paragraph paths.
The original and copied note indices can differ. The current
`inherit_template_callback_locations` comparison at `:3887` stays
the copied Header/Footer rule and is called only on that path at
`:4974`.

After all structural publication, reacquire each retained and copied
normal-note destination by `(kind, part, note ID)`. Walk its bound
execution and current physical owner in the existing format traversal
order at `:1994`. Compare the actual executed item/child shape and
original AST item path. Consume every bound item and preserve the
existing completion rule `position == current.items.len()` or
`position == 0 && current.required_paragraph` at `:2105` and `:5093`.
The latter covers the structural paragraph inserted by the existing
cell writer at `crates/rdocx/src/document.rs:66629` when execution
emits no item in a required-paragraph cell. That placeholder has no
original AST paragraph, scalar count or callback occurrence. Preserve
the same required-paragraph behavior on legacy, versioned and
formatter routes. Keep the distinction from an executed scalar whose
formatted value happens to be empty. The normal mismatch checks
still apply to a nonzero incomplete walk.

Only a call with a user formatter captures the original public
paragraph snapshot and builds or consults the public location map.
Keep the existing gate at `template.rs:4321` and
`document.rs:65776`. Ordinary legacy and versioned runs validate
the same actual owner and execution topology without opening that
view or requiring public locations. For a formatter call, resolve
each actual executed paragraph that can invoke it to the checked
original public location, using the original AST item index and
checked child path. Key this correspondence by actual destination
note and expanded item path. The required empty cell branch above
needs no location entry. An append can change owner indices and
offsets without changing either note identity. Retained originals
and orphan intermediates use the same owner and execution checks.
Complete the location and correspondence preflight before assigning
the formatter. Reuse it for format preparation without a second
Source reservation. Preserve path and occurrence behavior, and
assert generated owners independently from reopened note IDs and
rewritten refs.

Include an admitted note with a nested cell and a required empty
paragraph after zero inner items, with an active sibling scalar
outside that cell. Use existing cell placement and note owner
discovery before selecting a fixture. Reopen the actual note's
cell and assert its required paragraph remains. All three routes
preserve the active sibling scalar. The formatter supplies the
sibling's original physical location and the existing occurrence
order, with no occurrence for the structural cell paragraph.
A paired present-empty-value scalar inside the same admitted cell
still counts and reaches the formatter with its original location.

F341 revision2's unnamed tagged header/footer removal and redundant relationship retirement remain its policy. Do not garbage-collect notes because a header disappears. A positive late-header fixture uses two body range copies with a Loop bookmark and a header REF that forces a copied header, the header's own `for item in header_items` holds only a note reference, `header_items:[H]`, and the note is `{{ item }}`. No body/header scalar exists. The original draft calculated count3 from the original empty note and two assumed H allocations, with every late note bound before formatting. A zero-body variant that still structurally replays the original header before it disappears retains that actual orphan allocation: expected original-empty plus orphan-H, count2, while removed-header callbacks remain zero. The later observed allocation trace governs this ordering case.


### Observed late Header allocations on the integrated F-X394 base

A private F-X339 prototype on source `bc20732335883cf6940aef2237ec3fbc36dad51c`
reached the authored A19 positive and removed-Header fixtures through the
legacy, versioned and formatter routes. These are current diagnostics
independent of the missing historical 49 cases.

The original positive count3 calculation and its three failing
assertions remain historical. Reopened output and actual copy tuples
establish count6 for this positive fixture under the existing rule
that retains and counts every actual normal-note allocation. Note ID
2 is the retained empty original. The two Body imports select physical
original Header owner 0 and allocate note IDs 3 and 4. The verified
original Header scope leaves `item` deferred for both intermediate
notes. The original Header then runs its own loop and retains orphan
note ID 5 with value H after its section relationship disappears.
The two actual copied Header loops allocate IDs 6 and 7 with value H.
The reopened parts `/word/header1-merge-1.xml` and
`/word/header1-merge-2.xml` reference exactly IDs 6 and 7. The
count2 result for the removed-Header control holds. That archive
retains IDs 2 and 3, with values empty and H respectively, and no
reachable Header reference.

The reached original Header ownership matches its StoryId, exact
physical range and the same handed-back scoped Source in both Body
imports. The first pre-repair Body import replaced the already reused
original Header's package Arc while its stored Source kept the old
Arc. The second import refused before companion publication. The
private reuse repair preserves the already admitted exact destination
package Arc and its live scoped Source. The producer keeps the previously
installed destination's exact ownership.

The pre-repair identity trace SHA-256 is
`89b8fae145e9471e2710bfaeb70e92aabbe51f155ed351e66ffe7e62a0af4f58`.
The integrated-basis allocation and reopened positive trace SHA-256 is
`c92b107245c1cf1ef61f9cf6ced8a24b65a54dc14fd7c379759941c78aae410d`.
The three positive traces reach the provisional assertion after the
actual save and reopen. The corrected fixture separately asserts the
original note location for each of its six formatter payloads, the
actual visible Header part links and the zero-copy expectations. The three corrected positive
checks and the three removed-Header controls passed on the paired
exact product. The full 63-case receipt SHA-256 is
`16003c0a039a7007b41d08b2ff46d42fe5a0acf83ca14a434492819ccffaa3ec`.

Static note-dependency cycles and recursive structural production are separate. The importer already deduplicates static dependencies per import. Context propagation must terminate on admitted static cycles without blanket cycle refusal. A note whose own repeat keeps producing fresh copies can exercise a different termination boundary. The current candidate has observed static cycles and measured graph work. Historical Base applicability and actual repeated structural creation require separate evidence under existing work enforcement. Any actual new defect is reported to INT with proof.

### 7. Preserve provider credit and Source lineage

Preserve actual `Arc<ScopedWordSource>`, physical Field owner lineage and current package joins through body, comments, normal notes and late copied stories. F339's reference trace is context metadata only. It supplies no new Source, producer identity, G/B allowance, copy grant or retained-note eligibility. No raw-byte equality fallback or generic-source reconstruction may borrow another Field's allowance.

Use the current selected F353 callable contracts through the real F333 Native callers. `compose_sources_with_retained_note_fields`, `rewrite_reference_source` and `repeat_source_with_work_outcome` return nested Results. Outer errors retain ordinary membership, registry, map, range, arithmetic, admission and selected new metadata errors. Only the actual producer-classified local/output normalized-work refusal uses the inner error. Preserve that typed channel through private helpers to its immediate known caller. Do not infer origin from text, error kind or later sticky state. Ordinary composition uses `producer=None` when retained-note producer eligibility is absent.

The actual scoped note receiver at `crates/rdocx/src/document.rs:38867`
uses `source_notes_with_producer_metadata_and_work_outcome`. An ordinary
outer loader error follows only the old checked zero-text reservation
and then Default on successful reservation. An inner normalized-work
refusal propagates immediately before a model or metadata is returned.
Success records separate producer metadata against the actual returned
model and Source/package pair, then delivers that same model to its
immediate installer. The older metadata-only signature is historical
compatibility material. Keep the actual F333 receiver and its reached
error order, without a second read, clone, new proof or latest-read
lookup.

Preserve Q432's reached-old-lower-error priority, rather than promising priority over later unvisited Native work. New metadata is never converted into empty-note success, successful Unknown or normalized-work refusal. Actual checked original story identity controls `enter_template_story` and its clearing. No caller ordinal or guessed path grants authority. Preserve selected G3/G4 actual owner, reservation, one-buffer completion and transaction rules. F339 does not implement substitute provider credit machinery.

Namespace completion, paragraph formatting, model/story writer roots and the separate template text-copy budget remain distinct unresolved producer boundaries. The selected repeat method does not close them. Preserve all original F333 acceptance obligations. F353/F333/F341 readiness, actual Source/copy/borrow qualification, retained-note producer coverage and Native typed propagation remain blocking. F339 adds no lower public callable and introduces no F353 dependency on F339.

### Semver and release-facing behavior

F339 adds no public signature change. Its intended compatibility classification is a patch-level behavior repair with intentional changes to existing successful renders, subject to the final sprint version decision and three-host union. The providers' separately selected public additions retain their own API/SemVer obligations. Copy-local lexical variables and implicit item properties take precedence over root values. G5, root item ROOT, previously renders all notes as `note ROOT`, the intended result is original `note ` and copies `note one`/`note two`, count5. G5b, root title TITLE and item titles A/B, previously renders all notes as `note TITLE`, intended original `note TITLE` and copies `note A`/`note B`, count5. Their formatter payloads change accordingly.

Outside-loop references retain original root resolution, including atomic missing-path refusal. Retained original/intermediate text and formatter payloads can also change under the explicit closest/earliest rule, as the sibling table shows. Comments' text and tag spelling stay verbatim. Do not describe this as changing only formerly refusing inputs or claim every existing successful template stays byte-identical. The INT must retain these concrete pairs in the eventual labeled behavior commit and release-facing AS_BUILT/release notes, with the sprint's approved version decision. This draft writes none of those delivery records.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Copy-local notes | `Document::render_template(&Value)->Result<usize>`, `render_template_versioned(&Value,u32)->Result<usize>`, grammar1 loop-only final-section shapes | Same render_grammar and actual import trace. Missing/refusal behavior remains grammar-specific | Original parse, evaluate, structural copy, source publication, saved/reopened values and referenced IDs |
| Formatter | Existing `render_template_with_formatter(&Value, &mut dyn FnMut(&TemplateFormatContext, &mut MailMergeFormattedText)->Result<()>)->Result<usize>` | Original and orphan normal notes included, comments excluded. Deferred empty scalar supplied to mutable carrier, count once | All validation and graph completion before first callback, final owner order, final package and count |
| Python | Existing `Document.render_template(data, *, grammar_version=None)->int`, None legacy or1 versioned, dict/string-key validation unchanged | Same Rust renderer, no Python formatter callback. Existing revision publication unchanged | Native local semantics, final installed Python parse/render/save/reopen and refusal atomicity |
| Physical owners | Body, row/cell, checked reference-only DrawingML/VML boxes, original/copied header/footer, normal footnotes/endnotes | Checked child ownership, actual note parts, both aliases, root header context | Per-reference scope, every physical rewrite, retained note inventory and callback payloads |
| Opaque comments | Existing comment copying and dependency scanner | No template owner or scalar callbacks. Normal-note dependencies separately use their actual allocation context | Nested copy IDs/dependencies preserved, comment text verbatim |
| WASM and CLI | No template surface | No new binding or command | No new exposure or local binding claim |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Copy context versus original | G1 outside missing refuses, G2 both orders each visible copy correct, G16 outer ROOT versus inner values | Existing lexical grammar and binding D1 ruling, current actual NoteCopy path | A14/A15, revision3 unverified |
| Original/orphan retention | Never delete normal notes to simplify binding. Every emitted scalar counts and reaches formatter | Adopted Q2/Q3, F329 pinned originals and actual final inventory | A1/A2/A6/A16 exact values/counts, unverified |
| Zero items and typo | Original deferred unknown is empty, active final typo still refuses, known root tags remain | Adopted Q4 and current deferred_expression | A10/A16/A17, unverified |
| Successful output changes | G5/G5b plus closest/tie original/orphan examples | Binding D2 acceptance, explicit Semver choice above | A12/A16/A22, old pairs retained, new pairs unverified |
| Normal versus non-normal note | Kind/part/ID required, separators/continuations not owners | template_note_identities, document55587 onward | A18, unverified |
| Namespace and checked source | Qualified Word elements/ID, aliases and shadowing, stable child identity, no synthetic offsets | Existing namespace helpers and Source operation ownership | A7/A18/A20, unverified |
| Structural/formatter boundary | No new note or header allocation after graph/binding closure and before formatting, callbacks do not run on missing-path/context preflight refusal | Existing transaction boundary, proposed common drain, current F3416053535e | A19/A20, unverified |

No numeric/unit/default/None policy is introduced. JSON truthiness, scalar leaf validation, filters, missing-path error classes and formatter run-property validation remain existing contracts. This draft does not claim imported schema validity merely because XML parses. Unknown markup retains existing source preservation, with final applicable schema/native qualification outstanding.

## Dependency readiness

F-X329, F-X331, F-X341, F-X353 and F-X333 are done in BACKLOG on integrated
sprint checkpoint `3174bab4b`. F-X333's production change is `c0acbfb53`.
The user approved its original physical paragraph formatter location in
`e7a3c4c35`. The current source is the provider for this review. HLD14
names F-X329. Reconcile it with this draft's proposed direct list at
approval. F-X353 is already a transitive prerequisite through F-X333.
Preserve that direction and the direct list proposed above.

The F-X333 progress record identifies the passing exact 126-case Native
bank, F-X329's 70-case bank, the six selected Native tests and the
same-operation Lower refusal control. F329 retained 56 prior results and
accepts the 14 reviewed A12 renders. F-X339's historical nine-call
representative below predates this checkpoint. Its current-source run
and F-X339 acceptance evidence remain due.

F338 reference-only text boxes are covered here, but its scalar defect remains an explicit outside control. F352 remains after F339 for the empty-inner/no-outer-content defect. It must not become an F339 prerequisite, which would create a cycle. Actual final composition must requalify the affected interactions after those stories land.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Original N1 two item footnote | Count5, body refs fn3/fn4, original note empty loop scalar, copies one/two, body callbacks0/1 then notes2/3/4 | v1/legacy/formatter | Retained N1 rows in top-level asserting test | Python/final union |
| A2 | N1 zero/one/three and loop-only | Counts1/3/7/5, original retained and counted | Existing N routes | Retained original rows | Final union |
| A3 | Loop-only section break | Same note binding without changing F341 relationship policy | v1/legacy/formatter bounded routes | N1 plus provider composition rows | Provider/final union |
| A4 | N2 title plus item | Count8, TITLE empty/original and TITLE one/two copies | Native routes | Original N2 | Python/final union |
| A5 | N3 normal endnote | Count5, en3/en4 own values, original counted | v1/legacy/formatter | Original three rows | Final union |
| A6 | N5 nested and nested endnote analogue | Original count15 retained for exact N5, outer orphans A/ and B/ counted, endnote analogue same structural policy | v1/legacy/formatter | Existing v1/formatter, historical G10 legacy as separate attribution, new asserted legacy/endnote rows | Final union |
| A7 | Row, cell, body around cell, reference-only DrawingML/VML and paired aliases | Count5 for simple cases, G7 count15, copied-note values/refs and callback locations correct | All promised modes, formatter where location exists | N8/N10, G4b/G4v/G6/G7 and new alias rows | Installed Python/schema/native union |
| A8 | N9 note if item | Count4, active copies has one/two and original x, no phantom original conditional scalar | Existing plus bounded cross-route | Original N9 and paired legacy | Final union |
| A9 | N13 object and N14 both kinds | Count8, implicit/name/root title policy and correct per-kind IDs | Existing Native routes | Original rows and namespaced pair | Python/final union |
| A10 | N6/N6b/N7/N11/N12 | Root TITLE unchanged, outside missing refuses, N7 count5, active typo refuses atomically, zero items count1 including legacy/formatter/endnote | Existing plus closure routes | Exact original inputs, no weaker substitutes | Final union |
| A11 | N4 comments and nested comment/endnote controls | Comment text and tags verbatim, zero comment callbacks, normal note callbacks still count. No comment owner added | Three routes, nested retained controls | Original N4 plus A21 | Final union |
| A12 | Existing successful output and unaffected controls | Explicit G5/G5b changed values/payloads above, unaffected old rows remain. F329 expectations use actual F331/F341-approved deltas only | Native/public consumers | Paired expected vectors, no universal equality claim | Integrated full union and labeled behavior disclosure |
| A13 | Actual predecessor composition | Actual331 + approved353/333 + current341 contract, no stale full-file overwrite. Every declared composed row asserted | Native/F329/provider probes | Composition pending, not revision1 credit | Final actual integrated providers/ancestry |
| A14 | G1/G1c outside ref before/after | Missing root item refuses with unchanged document/zero callbacks, available ROOT original ROOT, copies one/two | v1/legacy/formatter/loop-only variants | New per-reference assertions | Python/final union |
| A15 | G2/G2r, direct-plus-deeper and G16 | Each visible copy reads own reference scope, direct remaining0 beats nested1 regardless order, outer missing item refuses | Three routes plus bounded loop-only/row/cell | Calculated table and old G inputs | Final union |
| A16 | Equal-depth siblings, order reversal, repeated variable names | Closest/earliest original/orphan payloads/counts exactly table, every visible inner value correct. Repeated For names not deduplicated | Three routes | New table assertions and Scope-length mutant | Python/final union |
| A17 | Normal note A -> B, B own loops, duplicate direct/dependency reachability | Actual source IDs/parts mapped to actual new tuples, no root fallback. Retained intermediates count. No union | Three routes | Trace-backed graph fixtures pass in the 208-check Native receipt | Final union |
| A18 | Custom parts, aliases, foreign same local name, same ID across kinds, separators/continuations | Qualified exact identity, non-normal notes untouched, every physical alias rewritten | Three routes | Namespace/identity discriminator | Schema/source preservation union |
| A19 | Header/footer own loops, late copied-header note loop, zero/false section removal | Header root context independent of body, late notes all bound. Count6 positive on the observed prototype and count2 disappearing-header fixture, including actual retained orphans | Three routes and first/even/footer variants | Concrete late fixture plus F34144 and A11/A12 controls | Actual provider/final union |
| A20 | Actual Source and formatter staging | No manufactured authority, selected353 real producer/reservation/completion protocol and typed333 propagation, graph/binding errors before callbacks, all contexts consumed | Native/source operation | Source owner/trace counters, late allocation and malformed-path controls | Provider source/work union |
| A21 | Comments nested in notes, endnote nested route, notes reachable through comments, static cycles | Opaque comment text, original comment dependency root policy, allocated dependency's actual import context, finite static-cycle handling and exact counts | Three routes | Twelve current Footnote anchor and reply order routes and the single-anchor root and missing-root retry passed on their pinned candidates. Keep the exact remaining comment and structural coverage named below. | Admitted schema/native union |
| A22 | Repeated independent render and refusal/retry | No leaked context, same fresh result/count/callback order, input unchanged on refusal | Native and Python final | Operation-local state probe | Installed Python final |

All A rows are required. New calculated expectations are not observed passes. Numeric new IDs assume the explicitly defined minimal fixture, while custom-part/combined cases must pin the actual reviewed allocation vector before adoption. Do not weaken a source route because a prototype hits internal correspondence errors.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Historical original 32 and reconstructed 17 | Keep the two reports and their route labels separately attributed. Rebuild each documented runnable shape as a named current-source fixture. | Assert fresh values for all A1 through A22, including repaired D1 and disclosed successful-output changes. | Dropping an acceptance case or claiming the historic carrier has been recovered |
| G1/G1c plus root available | Reference before/after range, zero/one/many | Outside missing remains error, available ROOT versus per-copy values | Last reference or union driving every note |
| G2/G2r and direct after deeper | Same origin, different deeper contexts | Independent visible copies, closest remaining candidate wins | Global scope slicing, blanket conflict guard |
| G16 and repeated name | Outer direct plus inner reference, same name shadows | Exact table values/counts and ordinary outer missing refusal | Deferred inner name hiding an active error |
| Equal-depth item/node sibling order | Retained original and orphan, root RI/RN | Explicit 8-callback table | Union, dropped orphans, unspecified tie |
| Reference-only box versus scalar box | Both checked aliases, DrawingML/VML, row/cell nesting | Reference-only works, G4d/G4e retain F338 attribution | Excluding all text boxes or silently repairing another story |
| Graph and opaque comments | Direct/indirect duplicate edges, custom parts, static cycles, equal-depth fan-in and zero-depth exit discriminator | Exact actual tuple mapping, finite simple minimum-depth/earliest route, actual importing comment-anchor context and no comment interpolation | Origin-ID-only keys, global predecessor, naive cycle-edge pruning or all-allocation root replay |
| Late header and disappearing header | Root header own For, body copied header, F341 removal | Drain to quiescence, all retained normal callbacks | First allocation snapshot, discarded orphan bindings |
| G5/G5b and identity/custom formatter | Successful Base/prototype pairs | Disclosed new copy-local payloads | False output-equivalence claim |
| G10c/d/e | Empty child and outer plain/scalar content | Historical Main G10c refusal remains attributed to its original source. Integrated F-X405 preserves the corrected Main result. The separate late generated related case remains within F-X352, and the outer-text case remains correct | Pretending outside finding fixed or deleting its control |

## Rejected alternatives

- Global origin-note loop names, including a multimap or union used for all copies. They do not identify the actual copy's reference.
- Refuse shared notes when contexts differ. The binding ruling requires support.
- Replay the origin's root execution when no context was found. It hides lost provenance and repeats D1.
- Remove originals/intermediates, skip their scalar entries or suppress empty callbacks. Q2/Q3 prohibit that shortcut.
- Treat comments as new template owners. Q1 adopts verbatim text, and no new callback location or Python API is requested.
- Read current note IDs from stale origin XML or make closed-wrapper offsets authoritative. Imports and normalization change those coordinates.
- Freeze all allocations before copied-header replay or grant credit only from a final catalog. Actual producers can allocate later and can need credit before the first charged clone.
- Widen a Field budget or bypass exact Source ownership to make composition pass. That is the unresolved353 provider invariant, not a permitted339 fix.

## Test plan

Test gate: regression. Add one top-level `#[test] fn template_range_notes_read_their_iteration()` beside F329's existing test in `crates/rdocx/tests/integration_test.rs`, not an invented enclosing `mod tests`, and no new file/binary. Related graph/identity assertions may use the existing template unit module when public outputs cannot expose the exact bookkeeping. Public API fixtures remain the acceptance proof.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Future design prototype, unverified | regression | Named replacements for the documented historical cases plus all D1/D2/S1 and new graph and late Header fixtures on the actual Base and revised composition | Actual caught outcomes versus assertions kept distinct, complete source/config/artifact/log identity |
| Claim/local scoped | regression | New asserting test on actual completed providers before source repair | Genuine old-source semantic RED, not missing API/compile failure |
| Local scoped | regression | Fixed asserting matrix and F329/F331/provider controls | Exact values, IDs, retained counts, callback payload/order and atomic errors |
| Local scoped | negative controls | Original K1..K7 refreshed by actual source applicability, K8 equivalent disposition retained, new controls below | Real named assertion or value mismatch and exact restore, no invented kill counts |
| Local scoped | source/work | Actual qualified site scans, trace-to-tuple join, finite simple-route resolution, Source lineage, context queue and callback frontier counters | No source/value equality authority, all actual distance/reachability visits and storage measured, no duplicate owner processing |
| Local scoped | risk rider | Scoped check, fmt, strict changed-crate clippy, prose/adapters and independent microscope | Exact source and required zero defects/smells/nitpicks |
| Unfinished design evidence, unverified | regression | Revised standalone integration/regression and final proposed-composition per-case comparisons from interrupted pass1 obligations | No inherited pass from v0, old partless cut, rejected333 or changed current tests. Schedule with INT when actual revised source exists, not per command invocation |
| Final sprint union | regression/oracle | Full integrated workspace/CLI, installed Python template consumers, hash harness and applicable source/schema/native/three-host union | Actual final source, no worker rerun of broad suites merely for paperwork |

Required negative edits retain original K1 origin replay, K2 root originals, K3 no remaining deferral, K4 last-copy scopes, K5 no endnotes, K6 skip child programs and K7 skip emitted deferred scalar. K8's dropped legacy arm remains equivalent unless a concrete new route proves otherwise. New precise edits are: restore last-reference origin map, union sibling names, slice by Scope length, ignore closest/direct candidate, reverse earliest tie, use one global predecessor, prune a zero-depth cycle edge without residual reachability, ignore part/kind, omit transitive trace, omit post-header drain, skip retained orphan callbacks, replay a context twice/leak it across operations, and discard actual Source authority. Each must have its specific A-row killer. Graph/cycle and provider mutants remain unperformed and cannot be assigned historic counts.

Keep the historical original 32 and reconstructed 17 separately attributed. List the documented former cases covered by each new test, required route and actual outcomes. Run the rebuilt fixtures on the real Base and changed source. Entries for G16 and G8/G10/G11b/G12/G12b retain their original attributions even when the corresponding fresh fixture passes. Leave the unenumerated eighth extra shape in the old phrase "8 legs" without a new identity.

Use the current sprint's shared Cargo target, active build limit,
distinct artifact fingerprint and debug Native stack settings.
Preserve each Base and candidate source, configuration, executable
and exact matched selector identity. Keep complete workspaces and
external oracles over the integrated result. The stored historical
private target and platform settings describe their own sessions.


## HLD impact

- `docs/hld/10-bindings-spec.md`, template paragraph. Proposed replacement/addition: "A comment is not a template owner. A comment copied with a range keeps its text and tag spelling verbatim. A normal note copy evaluates in the bound lexical scope of its actual source reference, with only deeper unexpanded For variables deferred. An outside-loop reference retains original root resolution and ordinary missing-path refusal. When several references in one copy reach the same normal note, the closest remaining loop context wins, then the earliest concrete source reference route. Transitive selection uses simple reference routes without a repeated actual normal-note identity, so static zero-depth cycles cannot create an infinite tie. The original normal note and unreferenced intermediate copies remain in the package. Their emitted scalar tags pass through the existing formatter and occurrence count, including empty text for deferred variables or unavailable implicit names. Available nondeferred root properties still evaluate, and an active copy's missing path still refuses without publication. A retained original uses its closest original source reference and never supplies a copied note's deferral. Existing successful renders can therefore change from root values to copy-specific values."
- `docs/hld/14-development-backlog.md`, F339 body and dependency field at approval. Replace the incorrect statement that comments are evaluated as root programs with: "Normal footnote and endnote copies inherit their actual reference's lexical iteration context. A normal note also referenced outside loops retains root evaluation for that original owner. Comments are not template owners, and their copied text and tags stay verbatim under adopted Q-F339-1. Retained originals and intermediate notes remain formatted and counted under Q-F339-2/Q-F339-3. Pin nested notes, comments and endnotes, physical reference owners, zero items, and changed successful root-shadow outputs. Existing successful output changes are intentional and disclosed in HLD10." Align the proposed provider order and preserve the intake/Q50 provenance. Any heading/title normalization belongs to the INT's existing shared records, never a new F-ID.

No HLD04 intent change is planned. Its scoped Source/copy-preservation discipline is a required constraint. If the prototype needs a contrary packaging policy, revise this contract before implementation instead of silently editing an unlisted HLD file.

## Risk routing

| Trigger | Reading and obligation |
|---|---|
| Shared semantics across consumers | Differential-testing composition guidance, exact Native routes and final installed Python agreement, with root/original/copy lifecycle and callbacks |
| Grammar, scope, empty collections | Zero/one/many, explicit/implicit properties, shadowed names, same-note reference order, active error versus deferred orphan and source topology |
| Parser/serializer and XML source | HLD04/HLD06 source preservation and qualified names. Trace all alias/part/ID joins, preserve unknown XML and original Source authority, no new broad XML validator |
| Checked Source and copied Field ledger | Selected current353 actual producer, physical Field lineage, prepared one-buffer completion and typed333 receiver/error frontiers, pending approval and actual qualification. No budget increase, trace authority or other-Field borrowing |
| Operation-local data and finite graph | Instrument actual scanned nodes/edges, distance/reachability traversals, storage and queue events. Prove simple-route cycle and late-producer closure under real source. No constant counter standing for unvisited work |

No public numeric, trait/generic/crate/module/feature or binding signature change is proposed. The providers' selected public callables and changed existing capture signature are owned and reviewed by those providers, not approved through this consumer draft.

## Hash harness

Expected unchanged by F339 relative to its actual predecessor, since no sample renders a template. The 49-entry baseline remains `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb` and is never re-recorded. Old fix/comp49 matches and the pass1 actual composed hash match retain their exact old sources. They do not qualify revision3, current F331 or a future353/333/341 composition. The 49 semantic observations above are a different inventory from the 49 hash-harness entries. Final integrated qualification and any other story's declared reviewed delta remain with the INT.

## Implementation checklist

- [x] Complete the actual revision3 prototype, finite simple-route transitive/reference graph, cycle/tie discriminators, common late-producer drain and Source trace before calling the design verified.
- [x] Obtain independently reviewed approved353/333/341 contracts and align HLD14 dependencies/comments at339 approval. Re-pin actual integrated providers and ancestry before claim.
- [x] Preserve original32 plus later17 observations and actually run revised D1/D2/S1 and proposed count/payload fixtures, with real Base/prototype producers.
- [x] Add top-level asserting regression, actual predecessor RED, then implement private reference contexts and actual tuple join with no origin-map fallback.
- [x] Complete all original/new mutants, graph/cycle/source work controls, exact restoration and local scoped checks. No unverified kill counts.
- [x] Update exactly HLD10/HLD14 as reviewed and retain all intentional successful-output deltas.
- [x] Obtain independent contract and implementation microscope until0defects0smells0nitpicks. This designer cannot supply either verdict.
- [ ] Prepare/integrate only through the workflow. Keep final CLI/workspace/Python/hash/schema/native/three-host acceptance pending until actual integrated union.

## Contract closure and review-finding disposition

| Finding | Current revision3 design response | Evidence status |
|---|---|---|
| D1 | Actual reference sites, actual current NoteCopy join, separate original/copy policy, remaining For identities, closest/earliest and complete drain | Designed, actual prototype/graph/cycles/all promised routes UNVERIFIED, fresh independent closure required |
| D2 | Exact G5/G5b and new orphan/tie pairs, truthful Semver and HLD10/release-facing disclosure | Contract wording corrected, revised-source pairs UNVERIFIED |
| S1 | A7/A19 explicitly include reference-only DrawingML/VML, header-own loop and body-around-cell, with locations and alias closure | Old observed values retained, revised source UNVERIFIED |
| N1 | Top-level integration test in existing entrypoint, no fictitious mod tests or new binary | Design corrected, no code written |
| N2 | Formatter consumer includes originals and orphans, empty payloads and exact count tables, actual mutable carrier signature | Design corrected, revised callback executions UNVERIFIED |
| N3 | HLD10 covers zero copies, unknown implicit names, available root tags and actual outside-reference root behavior | Proposed wording, not canonical or executed |
| N4 | HLD14 comments correction listed, nested endnote/comment/dependency fixtures required in A6/A11/A21 | Proposed approval alignment and tests, UNVERIFIED |
| N5 | Actual F320/F331 content and LOCAL891151da pins, current3416053535e, selected current but unapproved353/333 contracts distinguished | Read identities verified, actual final composition UNVERIFIED |

Public operations and ownership are concrete, with no added public shape. Bindings keep their existing input/default/error contracts. The crucial technical closure blockers are actual qualification of the selected finite simple-route graph/cycle rule, transitive/source and comment-anchor correspondence through delayed note publication, complete copied-header late drain and current provider Source/copy/error integration. A complete template and answered rulings do not discharge them. No new confirmed finding is asserted by this private phase.

## Open questions

No new user decision is requested. The following original adopted recommendations are preserved verbatim, with the D1/D2 clarifications above. Source is custody revision1 lines243-246 and the standing user/INT rulings recorded by pass1.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F339-1 | F339 A11/A21, HLD10/HLD14 | Keep comment text verbatim, do not add a template owner or callback category | Answered, original adopted text below and binding INT ruling. HLD14 alignment required at approval |
| Q-F339-2 | F339 A1/A2/A6/A14/A16/A19, F329 originals | Keep original and intermediate normal notes. An original can remain referenced outside a range, so it is not always an orphan | Answered, original adopted text below, clarified by binding D1 |
| Q-F339-3 | F339 A1/A6/A16/A19, formatter consumers | Every emitted saved normal-note scalar, including retained/orphan empty values, follows the existing formatter/count path | Answered, original adopted text below |
| Q-F339-4 | F339 A10/A16/A17 | Accept zero-item deferred unknown tags, preserve active-copy missing-path refusal | Answered, original adopted text below and partial-review G12b attribution |

### Verbatim adopted recommendations

| ID | Question | Recommendation |
|---|---|---|
| Q-F339-1 | The story names comments, but comments are not template owners on the Base, inside or outside ranges. Make them owners here? | No. Keep comments verbatim, pin it (A11) and say so in HLD 10. Owning comments is a new owner kind with its own inventory, formatter locations and Python surface, and no reported need. Adopted |
| Q-F339-2 | The original note that the copies replace stays unreferenced, as F-X329 keeps it. Keep it, with its loop tags rendered empty, or remove it? | Keep it. F-X329's A2 row pins it, a REF from the final section's header resolves into it, and removal is element-level note surgery under scoped sources. Adopted |
| Q-F339-3 | The original note's empty loop tags reach the formatter and the count, as its root tags already do on the Base. | Keep. Every scalar of the saved package passes the one formatter path, and skipping some would need a marker read at five sites. Adopted |
| Q-F339-4 | With no items, a misspelt name in a note inside the range no longer refuses, as the range's own body already does not. | Accept. The note follows the body's zero-item rule, and every copy still refuses a misspelt name. Adopted |

| Ruling | Affected rows | Status and provenance |
|---|---|---|
| Per-reference support, no blanket context refusal | A14-A21 | Binding user ruling carried by completed pass1. No approval or prototype pass inferred |
| Disclose changed successful outputs | A12/A16 and Semver/HLD10 | Binding D2 ruling. Concrete expectations proposed, execution pending |
| Closest/earliest retained-original/orphan tie, finite simple-route cycle policy and actual importing comment-anchor context | A16/A17/A21 | INT adopts the revision3 design recommendation under the standing ruling. Explicit and unverified, requiring independent review and named fixture qualification before approval |
| Current F353/F333 selected callables and source/work closure | A13/A19/A20 | Current seven-callable and typed receiver contracts reconciled in revision3, still unapproved and unqualified. No invented callable API or339 prerequisite cycle |

Canonical normal design draft only. A different actual author must perform the future independent F339 contract review. No approval, claim, LOCAL provider completion or final acceptance is claimed.


## Retained evidence paths, Q-S961-INT-456

INT adopts current contract pass1 N1 and names the exact R2 custody root and retained filenames above. Historical provider read snapshots remain separate from current sole provider contracts. This corrects evidence location only. All actual graph, source, provider, prototype and final qualification remains pending. The49 semantic observations and49 hash entries remain distinct.


## Historical provider contract reconciliation adopted by INT

The integrated readiness and actual receiver sections above govern the present design. The rebind and interface index preserve the evidence and source epochs of their adoption.

Root adopts this bounded rebind after genuine independent provider-rebind contract pass1 returned zero defects, smells and nitpicks. The complete64785-byte revision3 prefix167c5d96 and all22 acceptance rows remain byteexact. The following current-provider interpretation supersedes only the historical approval-state, seven-only surface and two-channel factory descriptions identified below.

F339 remains draft. The existing named revised-source graph, source/comment-anchor, borrow/drain/error and representative fixture qualification required before approval remains unperformed. This adoption removes obsolete provider approval-state claims without granting approval, claim, implementation, runtime or provider completion. HLD10/HLD14 approval-time alignment remains pending.

# Proposed F339 current-provider contract rebind

NORMAL author material for different-agent assessment and Root adoption. This is an append-only amendment proposal to the existing sole draft, not another plan, a review verdict, an approval or a source grant. The complete64785-byte revision3 plan167c5d96 and clean current-contract-pass3 remain unchanged. Exact full identities are in READSET.json. Preserve all22 A rows and Q-F339-1 through4 verbatim. No acceptance, prototype requirement, historical failed observation or final rider is deleted.

## Facts and supersession at the historical read pin

CURRENT-RUN-FEATURES.json binds the actual run-state read, not an interpretation of delivery-table wording. F329/F331 are completed. F333/F353/F362 are approved and unowned. F341 is reviewed with recorded integration bac288b96dca1f793d59a54e23a190671388f69f, not running and not completed. F339 remains draft/unowned. F405 is running. CURRENT/BACKLOG's pending/in-progress labels are retained in their own vocabulary. No status changes are proposed.

F329 integration615790ca, F331 integration71b2cb7d and the recorded F341 integration are actual ancestors of this packet's read HEAD. That ancestry does not turn F341 reviewed into completed. The three current sole F333/F353/F341 plan headers are approved. Their old embedded statements that the same plan stays draft preserve their original author epochs, not a competing present status. Approval supplies selected contracts only.

Supersede the current-read interpretation of F339 lines19,222,330,346 and378 that describes these providers as unapproved/draft or limits F353's entire selected surface to seven additions. Preserve those paragraphs as historical provenance after this operative rebind. Their source/API availability, qualification, provider completion and claim prohibitions remain. The original seven methods remain in F353, but the current approved total is39 additive public callables plus the separately changed capture_element generic. F339 introduces no public callable or duplicate accounting mechanism.

The old linear scheduling phrase F329 -> F331 -> F353 -> F333 -> F341 -> F339 is not the current causal graph. Current direct F339 dependencies remain F329, F331, F333 and F341. F341's approved mechanism depends on F329, and its existing F331 ancestry does not require unfinished F333/F353 before its implementation. F333 requires F329/F353. F353 requires F331/F360/F362. F362's approved dependency list includes F331/F363/F393/F405. These are inherited provider edges, not new direct F339 edges. F352 remains after F339/F405, never a reverse F339 prerequisite. This proposal changes no graph status or LOCAL allocation.

## Exact selected callable and consumer graph

PROVIDER-API-INVENTORY.json reproduces the exact39 declarations from current F353 with provider line anchors. It is a pinned contract index, not a second implementation or an assertion that these methods exist. Static current Root source contains none of those39 definitions and no NativeProducerFailure declaration. Therefore no new method is currently callable merely because its plan is approved. Rebind actual implementations and all live callers again at legitimate claim Base.

Use F333's operative Q560 consumer adoption at lines557 onward and F353's Q560 complete public/root and Q1680 consolidation. Their scope is public39, provider-private309 enclosing nodes,19 provider files, and F333's56 current Native owners/159 selected calls, including its expressly ordinary restart_numbering exclusion. These are provider inventories, not an obligation to fabricate a F339 call for every signature. F339's changed reference/trace/drain consumers join the real applicable Native typed paths, without leaving a newly reached producer flattened at an intermediate helper.

| Existing or selected consumer | Governing exact provider interface | F339 disposition |
|---|---|---|
| Reference operand analysis and checked recipe | bookmark_reference_instruction_target and bookmark_reference_edits, F353952/956 | Keep actual current Source/topology/qualified occurrence. Pure recipes return no Source authority or producer classification |
| Initial, wrapper, gap/item and aggregate Source composition | compose_sources_with_retained_note_fields, F353962 | Same pieces and real producer option. None only where retained-note producer eligibility is genuinely absent. No extra ordinary composition sibling is invented |
| Reference/identity rewrite | consuming rewrite_reference_source, F353968 | Keep actual renames, other edits, original Source and returned maps. Preserve distinct ordinary and work outcomes through import/trace/drain |
| Actual materialized repeat | repeat_source_with_work_outcome, F3531078 | Consume only the real selected producer result. Requests, equal bytes and trace context do not earn credit |
| Story activation | enter_template_story, F353974 | Use the actual checked expanded-original owner, clear at its existing boundary. Header/body origin or optional part name alone is insufficient |
| Template note factory and its immediate fragment receiver | source_notes_with_producer_metadata_and_work_outcome, F3532534 and F333662 | Use this combined result at the actual factory, not the older metadata-only sibling. Carry only that real call's completion to the actual current Native receiver |
| Other actual note reads, model/read-backed writes, comments, publication, namespace closure, formatting and text-copy roots | F353's selected with_work_outcome siblings, exact declarations in the index | F333's same substantive typed cores carry tags to the actual policy owner. No public facade flattening inside the active F339 path |

A F339 trace still observes every actual qualified reference occurrence before identity deduplication, joins the complete returned NoteCopy batch by actual kind/part/old and new IDs, and records per-import contexts. It does not consume a new provider frame, mint a producer or derive Source from a route key. If an actual newly reached producer lacks one of the selected current typed continuations, report that exact caller before source selection. Do not fall back to the old seven-only assumption or invent another lower API.

## Private error and caller closure

Reuse the F333-selected crate-private NativeProducerFailure in existing Native document.rs: Ordinary(crate::Error) and NormalizedWork(rdocx_oxml::OxmlError). This is neither a public Native error nor a new F339 type. Arbitrary Native/Oxml errors and callback Results enter Ordinary. Only consuming an actual inner normalized-work failure from a selected lower producer creates NormalizedWork. An old catch keeps its original branch and payload. A swallowed error's tag dies at that catch and cannot classify a later callback, metadata error or sticky state.

The selected new drain_template_allocations keeps all its existing proposed document/program/work/pending_drawings/evaluation operands and lifetimes from F339 lines97 onward. Its operative return becomes std::result::Result<(), crate::document::NativeProducerFailure>. It is one substantive private drain, not a forwarding adapter or a second execution. The same typed result propagates through actual shared replay/import/publication helpers into F333's render_grammar_with_producer_outcome. Existing public render methods retain their exact arguments and Result<usize>. F339's producer-free graph/site/context resolution helpers keep their proposed crate Result values and are mapped to Ordinary only at their actual consumption point. No reference predicate is replayed to identify a cause.

For compose, rewrite, repeat and other work siblings: outer Err is the actual ordinary producer error, Ok(Err(old)) is the real selected normalized-work refusal, and Ok(Ok(value)) is the genuine successful old value. Preserve reached membership, registry, range/map, arithmetic, admission, metadata and I/O error order. A callback with identical historical variant/text remains Ordinary. The independent template-copy budget failure remains ordinary even when a Field guard also exists. Do not select the named Field refusal using error text, a global flag or a later resource query.

The actual main template policy owner maps only NormalizedWork to the selected existing F333 reason. F336's part suffix belongs only to its genuine checked related-owner boundary and actual physical part, not every F339 note. Preserve exact existing owner/callback semantics and every earlier provenance refusal. No F339-specific public error is added.

## Combined loader and completion lifetime

The selected signature is source_notes_with_producer_metadata_and_work_outcome(&mut self, source:&ScopedWordSource) -> Result<Result<(CT_Footnotes, Result<()>)>>. The three levels have different meaning:

1. Outer Err follows only the actual old ordinary loader error branch. Execute the existing zero-text reservation at its old position using reserve_template_text_copy_with_work_outcome(0). Its ordinary error stays Ordinary, its genuine inner Field-work refusal stays NormalizedWork, and only successful reservation permits the original Default. No model Read or retained binding is recorded for fallback.
2. Ok(Err(old_work)) immediately propagates NormalizedWork. No notes were returned. It cannot take malformed-note Default.
3. Ok(Ok((notes, metadata))) installs the same actual returned notes. Metadata success permits only the real current package/Source/model binding. Metadata Allocation/Size is staged in F333's actual completion/Native owner with persistent incomplete status. It neither becomes Default nor Unknown nor normalized work.

The older source_notes_with_producer_metadata remains a selected compatibility method, but flattens the work channel into its outer error and is not the current template factory choice. F339185's two-level factory description is historical where it conflicts with the three-level rule above. Other note readers use their applicable typed sibling without pretending to deliver the factory's producer completion.

Keep the real ScopedDocumentRead optional output borrow and ScopedNoteReadCompletion selected by F333. The immediate fragment caller receives this call's completion with the actual Source/package/model custody. The installed notes Arc, current Weak triple, physical locators and invalidation are provider-owned facts. End Field/source/package borrows before pending delivery, then reborrow only current actual entries. No second parse, clone of a model for credit, latest-read lookup, delayed attachable token or reconstructed Source is selected. Missing or contradictory custody is not repaired from note IDs, equal XML or F339's reference graph.

## Context, old finalization and compatibility

All revision3 lexical policies remain exact: finite simple minimum-depth/earliest complete physical route, actual For identities, separate retained-original winner and allocated-copy contexts, no blanket differing-context refusal, opaque comments, root header programs, retained originals/intermediates and their formatter counts. The common allocation/copied-story drain remains operation-local and reaches quiescence before complete binding and callbacks. Source authority stays in the original actual operation/lineage. Bound Scope borrows remain tied to input data. Only checked context/provenance keys survive an import, never a borrowed provider frame. Drop trace/queue/context state on completion or failure.

Preserve F341's current disappeared-header/footer skip, unnamed tagged-part removal and redundant relationship retirement. A disappeared note/body/cell/text-box owner retains its existing error. Removing a header does not garbage-collect normal notes or authorize dropping their already allocated callbacks. F341 reviewed integration and local evidence do not constitute the required F339 composed run.

Current Root template.rs3282 calls prepare_template_publication(before). Current document.rs33746 first executes prepare_and_reopen_staged, then validate_template_comment_publication(before), then returns the prepared candidate. F333's current Q560 order is binding: retain all old reached work through charts and this complete finalizer, select pending Native metadata only after old success, then drop evaluation and commit once. On the genuine no-change path retain the old absence of finalization and check pending just before the original count. Do not bypass comment proof, reorder it behind new metadata or add an unnecessary finalizer. F405's later parent-taking signature changes remain separately owned and require exact integrated caller rebind, not an invented F339 root or a completed F405 assumption.

The original Q432 reached-old-lower/new-call boundary remains: new metadata after a required successful old lower owner can precede later unvisited Native work. The new factory distinctions do not promise priority over all future work. Native completion metadata follows the separate old-finalizer law above. These are different real creation/consumer boundaries, not one generic early error rule.

## Acceptance, HLD and remaining gates

PRESERVATION.json binds every original A1-A22 row byte-for-byte and the answered Q1-Q4. A13/A19/A20 and the existing source/work tests now consume the current typed continuation. Preserve original32 and reconstructed17 attribution, all graph/cycle/comment-anchor/late-header fixtures, successful-output disclosures, meaningful mutants and exact restoration. Add affected discrimination using actual producers: ordinary loader fallback, real middle work refusal, successful notes plus metadata failure, callback collision, swallowed tag then later error, zero-change pending, old prepare/F407 error versus later pending, and main versus checked related-owner policy. These reuse F333's Q560-C01 throughC12 obligations and existing F339 carriers, not forged variants or another public fixture API.

F4c remains an unperformed post-provider related-range qualification owned by F336/F333. Its historical pooled-credit mask cannot qualify a F339 import, new same-part Source or representative composition. Required actual unbound note/endnote/import or generated-inside-root positives needing nonzero credit retain their provider conditional coverage stop. Name the real missing producer/custody operand if encountered. Never turn an obligatory positive into Unknown or invent an allowance.

Keep F339's exact HLD10/HLD14 impact only. HLD10 retains the adopted opaque-comment, lexical-copy/original/tie/count and intentional-output wording and adds the precise caller/error distinction without exposing private Native tags. HLD14 aligns the direct dependency list to F329/F331/F333/F341 and removes its obsolete promise of comment interpolation under answered Q1. Provider public39/HLD03/04/10/14/API/SemVer work remains F353-owned. F333 keeps its own HLD04/10/14 work. No HLD04 policy change or new F339 public/binding surface is selected.

Approved provider contracts remove the former approval-state blocker only. The existing F339 prototype/representative composition, physical source/comment anchor join, graph cycles/ties, common late drain, work/borrow/error qualification and full independent changed-contract assessment remain due. Claim still requires actual completed providers and applicable ancestry. F333/F353/F362 are not completed. F341 reviewed is not completed. F329/F331 ancestry does not fill those gaps. Full F339 LOCAL, installed/Python/Word/schema, unchanged49 hashes, scoped/independent implementation review, final union and delivery gates remain unchanged. No approval, source lease, Native run or completion follows from this author packet.


### Adopted exact provider interface index

The following index is the captured prospective contract, not implemented availability. Rebind against actual integrated providers at legitimate claim Base.

```json
{
  "provider": {
    "path": ".claude/plans/F-X353-design.md",
    "bytes": 633228,
    "sha256": "dd8aefa785cd3d9c49e3d9360769262c88fd9cb4776c9fe07bd2bb04a4e46479"
  },
  "additive_count": 39,
  "changed_existing_signature_separate": "capture_element<R: std::io::BufRead>(reader:&mut Reader<R>,start:&BytesStart) -> Result<Vec<u8>>",
  "methods": {
    "bookmark_reference_instruction_target": {
      "provider_line": 952,
      "selected_declaration": "pub fn bookmark_reference_instruction_target(\n    instruction: &str,\n) -> Option<(std::ops::Range<usize>, String)>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "bookmark_reference_edits": {
      "provider_line": 956,
      "selected_declaration": "pub fn bookmark_reference_edits(\n    xml: &[u8],\n    renames: &std::collections::BTreeMap<String, String>,\n) -> Result<(Vec<String>, Vec<(std::ops::Range<usize>, Vec<u8>)>)>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "compose_sources_with_retained_note_fields": {
      "provider_line": 962,
      "selected_declaration": "pub fn compose_sources_with_retained_note_fields(\n        &mut self,\n        pieces: &[(Option<&ScopedWordSource>, std::ops::Range<usize>, &[u8])],\n        producer: Option<(&ScopedWordSource, &[&crate::text::Field])>,\n    ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "rewrite_reference_source": {
      "provider_line": 968,
      "selected_declaration": "pub fn rewrite_reference_source(\n        &mut self, source: ScopedWordSource,\n        renames: &std::collections::BTreeMap<String, String>,\n        other_edits: &[(std::ops::Range<usize>, Vec<u8>)],\n    ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "enter_template_story": {
      "provider_line": 974,
      "selected_declaration": "pub fn enter_template_story(&mut self, original_part: Option<&str>);",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_notes_with_producer_metadata": {
      "provider_line": 1053,
      "selected_declaration": "pub fn source_notes_with_producer_metadata(\n        &mut self, source: &ScopedWordSource,\n    ) -> Result<(crate::footnotes::CT_Footnotes, Result<()>)>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "repeat_source_with_work_outcome": {
      "provider_line": 1078,
      "selected_declaration": "pub fn repeat_source_with_work_outcome(\n        &mut self,\n        source: &ScopedWordSource,\n    ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "reserve_template_text_copy_with_work_outcome": {
      "provider_line": 2327,
      "selected_declaration": "pub fn reserve_template_text_copy_with_work_outcome(&mut self, bytes: usize) -> Result<Result<()>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_paragraph_with_work_outcome": {
      "provider_line": 2329,
      "selected_declaration": "pub fn source_model_paragraph_with_work_outcome(\n            &mut self,\n            paragraph: &'a CT_P,\n        ) -> Result<Result<(CT_P, ScopedWordSource)>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "prepare_template_field_with_work_outcome": {
      "provider_line": 2334,
      "selected_declaration": "pub fn prepare_template_field_with_work_outcome(\n            &mut self,\n            current: &crate::text::Field,\n            frozen: &'a crate::text::Field,\n            normalize: bool,\n        ) -> Result<Result<crate::text::Field>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "install_template_prepared_fields_with_work_outcome": {
      "provider_line": 2341,
      "selected_declaration": "pub fn install_template_prepared_fields_with_work_outcome(\n            &mut self,\n            paragraph: &mut CT_P,\n            path: &crate::text::AcceptedRunPath,\n            fields: Vec<(usize, crate::text::Field)>,\n            frozen: Option<&'a CT_P>,\n        ) -> Result<Result<bool>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "prepare_template_field_from_read_with_work_outcome": {
      "provider_line": 2349,
      "selected_declaration": "pub fn prepare_template_field_from_read_with_work_outcome(\n            &mut self,\n            current: &crate::text::Field,\n            source: &ScopedWordSource,\n            normalize: bool,\n        ) -> Result<Result<crate::text::Field>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_body_item_with_work_outcome": {
      "provider_line": 2356,
      "selected_declaration": "pub fn source_model_body_item_with_work_outcome(\n            &mut self,\n            frame: &CT_Document,\n            item: &BodyContent,\n            ancestors: &[&[(String, String)]],\n            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],\n            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],\n            raw_origins: &[(&[u8], &'a [u8])],\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_document_with_work_outcome": {
      "provider_line": 2366,
      "selected_declaration": "pub fn source_model_document_with_work_outcome(\n            &mut self,\n            document: &CT_Document,\n            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],\n            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],\n            raw_origins: &[(&[u8], &'a [u8])],\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_document_from_read_with_work_outcome": {
      "provider_line": 2374,
      "selected_declaration": "pub fn source_model_document_from_read_with_work_outcome(\n            &mut self,\n            document: &CT_Document,\n            source: &ScopedWordSource,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_body_item_from_read_with_work_outcome": {
      "provider_line": 2380,
      "selected_declaration": "pub fn source_model_body_item_from_read_with_work_outcome(\n            &mut self,\n            frame: &CT_Document,\n            item: &BodyContent,\n            source: &ScopedWordSource,\n            body_index: usize,\n            ancestors: &[&[(String, String)]],\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_notes_with_work_outcome": {
      "provider_line": 2389,
      "selected_declaration": "pub fn source_model_notes_with_work_outcome(\n            &mut self,\n            notes: &crate::footnotes::CT_Footnotes,\n            endnotes: bool,\n            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],\n            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],\n            raw_origins: &[(&[u8], &'a [u8])],\n            prepare_drawing_namespaces: bool,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_comments_with_work_outcome": {
      "provider_line": 2399,
      "selected_declaration": "pub fn source_model_comments_with_work_outcome(\n            &mut self,\n            comments: &crate::comments::CT_Comments,\n            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],\n            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],\n            raw_origins: &[(&[u8], &'a [u8])],\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_comments_with_work_outcome": {
      "provider_line": 2407,
      "selected_declaration": "pub fn source_comments_with_work_outcome(\n            &mut self,\n            source: &ScopedWordSource,\n        ) -> Result<Result<crate::comments::CT_Comments>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_comments_from_read_with_work_outcome": {
      "provider_line": 2412,
      "selected_declaration": "pub fn source_model_comments_from_read_with_work_outcome(\n            &mut self,\n            comments: &crate::comments::CT_Comments,\n            source: &ScopedWordSource,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_glossary_with_work_outcome": {
      "provider_line": 2418,
      "selected_declaration": "pub fn source_model_glossary_with_work_outcome(\n            &mut self,\n            glossary: &crate::glossary::CT_GlossaryDocument,\n            text_origins: &[(&crate::text::CT_Text, &'a crate::text::CT_Text)],\n            field_origins: &[(&crate::text::Field, &'a crate::text::Field)],\n            raw_origins: &[(&[u8], &'a [u8])],\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "declare_source_w14_on_root_with_work_outcome": {
      "provider_line": 2426,
      "selected_declaration": "pub fn declare_source_w14_on_root_with_work_outcome(\n            &mut self,\n            source: ScopedWordSource,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "close_source_namespaces_with_work_outcome": {
      "provider_line": 2431,
      "selected_declaration": "pub fn close_source_namespaces_with_work_outcome(\n            &mut self,\n            source: ScopedWordSource,\n            scope: &std::collections::BTreeMap<String, String>,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_document_with_work_outcome": {
      "provider_line": 2437,
      "selected_declaration": "pub fn source_document_with_work_outcome(&mut self, source: &ScopedWordSource) -> Result<Result<CT_Document>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_paragraph_with_work_outcome": {
      "provider_line": 2439,
      "selected_declaration": "pub fn source_paragraph_with_work_outcome(&mut self, source: &ScopedWordSource) -> Result<Result<CT_P>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_notes_with_work_outcome": {
      "provider_line": 2441,
      "selected_declaration": "pub fn source_notes_with_work_outcome(\n            &mut self,\n            source: &ScopedWordSource,\n        ) -> Result<Result<crate::footnotes::CT_Footnotes>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_notes_from_read_with_work_outcome": {
      "provider_line": 2446,
      "selected_declaration": "pub fn source_model_notes_from_read_with_work_outcome(\n            &mut self,\n            notes: &crate::footnotes::CT_Footnotes,\n            endnotes: bool,\n            source: &ScopedWordSource,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_model_note_from_read_with_work_outcome": {
      "provider_line": 2453,
      "selected_declaration": "pub fn source_model_note_from_read_with_work_outcome(\n            &mut self,\n            note: &crate::footnotes::CT_Footnote,\n            endnotes: bool,\n            source: &ScopedWordSource,\n            note_index: usize,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "template_replaceable_texts_with_work_outcome": {
      "provider_line": 2461,
      "selected_declaration": "pub fn template_replaceable_texts_with_work_outcome(&mut self, source: &ScopedWordSource) -> Result<Result<Vec<String>>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "replace_original_template_literals_with_work_outcome": {
      "provider_line": 2463,
      "selected_declaration": "pub fn replace_original_template_literals_with_work_outcome(\n            &mut self,\n            source: &ScopedWordSource,\n            excluded: &[std::ops::Range<usize>],\n            replacements: &[(&str, &str, &[&'a serde_json::Value])],\n        ) -> Result<Result<(ScopedWordSource, usize, Vec<String>)>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "template_row_replaceable_texts_with_work_outcome": {
      "provider_line": 2470,
      "selected_declaration": "pub fn template_row_replaceable_texts_with_work_outcome(\n            &mut self,\n            source: &ScopedWordSource,\n        ) -> Result<Result<(Vec<String>, Vec<usize>, Vec<usize>, bool)>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "format_paragraph_with_work_outcome": {
      "provider_line": 2475,
      "selected_declaration": "pub fn format_paragraph_with_work_outcome(\n            &mut self,\n            source: ScopedWordSource,\n            children: Vec<(std::ops::Range<usize>, ScopedWordSource)>,\n            occurrences: &[(\n                usize,\n                std::ops::Range<usize>,\n                &str,\n                Option<&crate::properties::CT_RPr>,\n                Option<&std::cell::Cell<bool>>,\n                &[&'a serde_json::Value],\n            )],\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_imported_field_xml_with_work_outcome": {
      "provider_line": 2489,
      "selected_declaration": "pub fn source_imported_field_xml_with_work_outcome(\n            &mut self,\n            source: &ScopedWordSource,\n            owner: std::ops::Range<usize>,\n            value: &str,\n            escape: bool,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "rewrite_imported_source_with_work_outcome": {
      "provider_line": 2497,
      "selected_declaration": "pub fn rewrite_imported_source_with_work_outcome(\n            &mut self,\n            source: ScopedWordSource,\n            edits: Vec<(std::ops::Range<usize>, ScopedWordSource)>,\n        ) -> Result<Result<ScopedWordSource>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "paragraph_with_work_outcome": {
      "provider_line": 2503,
      "selected_declaration": "pub fn paragraph_with_work_outcome(\n            &mut self,\n            range: std::ops::Range<usize>,\n            scope: &std::collections::BTreeMap<String, String>,\n        ) -> Result<Result<CT_P>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "document_block_with_work_outcome": {
      "provider_line": 2509,
      "selected_declaration": "pub fn document_block_with_work_outcome(\n            &mut self,\n            range: std::ops::Range<usize>,\n            scope: &std::collections::BTreeMap<String, String>,\n        ) -> Result<Result<CT_Document>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "replace_block_with_work_outcome": {
      "provider_line": 2515,
      "selected_declaration": "pub fn replace_block_with_work_outcome(\n            &mut self,\n            range: std::ops::Range<usize>,\n            scope: &std::collections::BTreeMap<String, String>,\n            paragraph: Option<usize>,\n            placeholder: &str,\n            replacement: &str,\n        ) -> Result<Result<(Vec<u8>, usize)>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "replace_block_with_literal_input_with_work_outcome": {
      "provider_line": 2524,
      "selected_declaration": "pub fn replace_block_with_literal_input_with_work_outcome(\n            &mut self,\n            range: std::ops::Range<usize>,\n            scope: &std::collections::BTreeMap<String, String>,\n            paragraph: Option<usize>,\n            placeholder: &str,\n            replacement: &str,\n            delivered: &std::cell::Cell<bool>,\n        ) -> Result<Result<(Vec<u8>, usize)>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    },
    "source_notes_with_producer_metadata_and_work_outcome": {
      "provider_line": 2534,
      "selected_declaration": "pub fn source_notes_with_producer_metadata_and_work_outcome(\n        &mut self, source: &ScopedWordSource,\n    ) -> Result<Result<(crate::footnotes::CT_Footnotes, Result<()>)>>;",
      "status": "approved prospective provider contract, not current callable",
      "current_lower_definition_present": false
    }
  },
  "Native_transport": {
    "provider": ".claude/plans/F-X333-design.md:578",
    "type": "crate-private NativeProducerFailure with Ordinary(crate::Error) and NormalizedWork(rdocx_oxml::OxmlError)",
    "current_definition_present": false
  },
  "F339_public_additions": 0
}
```

### S96.2 draft alignment with integrated namespace publication

The adopted F-X353 proposal contains 53 callables after its S96.2
producer reconciliation. The 39-row index above preserves the earlier
contract. Use the integrated provider appendices for the full interface.

F-X333 owns translation of the real scoped Native body-item writer,
three rich replay compositions, rich final transport and the three
joint read sites. Preserve the original document, current installed
identity and optional paragraph-root observation as the success value
of a joint read. Only a reached Field producer's actual normalized
failure uses the separate work outcome. Keep the existing Native rule
that defers the root observation's I/O error and propagates its other
errors. The notes loader keeps its own metadata result, and only its
ordinary read error follows its existing checked fallback. Keep the
actual note Source and owner through the separate import context.

#### Native joins at the integrated checkpoint

1. The checked template program and deferred predicate are in
   `crates/rdocx/src/template.rs:1382` and `:1653`. Capture each actual
   selected structural reference and its lexical Scope while the
   repeat item is live at `:1844`, before that frame is popped.
   Preparation of originals at `:4534` computes each original's own
   route winner. Root originals use their established root context.
   Associate allocations with the immutable checked structural site
   identity and its actual selected copy. Namespace closure can move
   raw offsets, and identical XML bytes can name different owners.
2. In `crates/rdocx/src/field.rs:6934` and `:14824`, observe the
   qualified physical reference and its source identity before the
   generic note-ID deduplication at `:6945` and `:14859`. Keep the
   existing unique dependency discovery, traversal order and errors.
   Follow selected copied-comment dependencies at `:6935` and the
   real transitive note dependencies at `:7072`. The graph selects
   context. Existing allocations continue to supply actual identity
   and ownership, and the existing Source paths do the copies.
3. At `crates/rdocx/src/template.rs:4774`, join the actual imported
   source kind, part and ID to the actual destination tuple. Check its
   physical owner at `:4785` before using the copied scope in place of
   the current original-execution clone at `:4792`. Header and footer
   replay starts its own root context. The late copied-story replay at
   `:5017` can append real allocations. Drain them before formatter
   staging. Apply the separate normal-note callback correspondence
   above before `:1994`. The inherited-location call at `:4978`
   remains the copied Header/Footer path. Prove generated note owners
   independently in the reopened package.
4. The Native notes loader at `crates/rdocx/src/document.rs:38867`
   keeps the actual model and producer metadata. Actual Lower
   refusal propagates immediately. The existing checked fallback
   follows an ordinary notes read error. Preserve the current
   Footnote model, retained Source and package join for Field work
   at `:53504`. Normal Endnotes remain template owners with their
   own context and physical identity. Do not assume a Footnote Field
   balance for an Endnote. If an Endnote case requires Field work,
   trace its actual producer before touching provider scope.
5. F-X353's approved immutable-byte rule applies at the actual copy.
   The first producer validates the live Field. Subsequent copies
   may carry proof in the same operation for exact immutable output
   already filled by that producer, with the actual ranges and
   immutable demand partition. Each actual later copy still pays.
   See the approved transfer section in
   `.claude/plans/F-X353-design.md:8009`.

The first current-source discriminator combines N1 with
`scoped_template_original_related_note_reaches_actual_refresh_and_grammar`,
`scoped_template_imported_note_keeps_actual_published_source_for_next_reader`,
`replay_related_callbacks_keep_full_original_locations_and_literal_comments`
and the Q3312 selected comment-pair test, all in
`crates/rdocx/src/template.rs`. N1 must reopen body refs fn3 and fn4,
the original empty item and copies one and two. Its five callbacks
visit the original physical paragraphs with the existing staged order.
Q3312 covers an actual split comment anchor. The rebuilt A21 case
enters the actual selected comment dependency scan, allocates a normal
note with a checked owner and preserves literal comment text. The
nested Endnote and opaque-comment case and both nested same-anchor
orders passed. The current Native receipt includes static and active
graph cases. Additional mutation, predecessor and final checks remain
scheduled in the test plan.

### Cumulative Native note context preflight

The retained nine-call Main note representative reproduces both
earlier public reports byte for byte. All three loop-only routes
without a root `item` refuse and preserve the original DOCX. With
a root `item`, all three routes return five substitutions and the
three reopened notes each contain `ROOT`. The unshadowed routes
instead preserve all three `TITLE` values. The formatter visits the
two Main values before the three note values. The 16-file receipt
SHA-256 is
`8420cf273b8d0c8978b9a4efc4406b435abdf1fd326379de3b6fe30a9712a840`.
The original 49-case custody file and post-F333 qualification are
still outstanding.

### Sealed current scope and remaining qualification

The integrated-basis 82-selector run passed all cases. Its seal is
`e9d27047f54023970078bb305ee76662fb2f57f9e3056cd234e64c47f35d657c`.
It includes a real tight-cycle graph for the original and two
copies, with nine route searches, 156 actual distance-slot reads
and three visited-path blocks. Saved notes and exact copy IDs
establish the selected routes. A separate late Footer test removes
the actual later callback location only in its fault variant.
It proves zero Body callbacks and byte-identical rollback. These
tests qualify their specific ownership and graph paths. The actual
F-X329 provider snapshot passed, seal `b5a04c21e78a3247d7edb157a747c6ab0bdcdb8c269ab21a24ee4a63c8956eed`.

The unchanged product also passed 62 supplemental selectors, seal
`84fc17c9b841e569fd9c46e06d1f10c3252cfccbbcf7949bad8a184d46ea800a`.
Keep the actual case-by-case coverage record in the scratch proof.
It covers the new section and checked row/cell controls, implicit
items, same-instance comment retry, scope ordering and active
duplicate graph paths. The exact original and revised G5/G5b
public client ran both cases on the three routes at each source,
seal `f10091141af1335f12853cdeb9f7ebe08ff4d0d774f47585f7ab424df01d3fa2`.
G5 moves saved values from ROOT/ROOT/ROOT to empty/one/two.
G5b moves TITLE/TITLE/TITLE to TITLE/A/B. Both preserve count five.
The original paragraph location remains the callback contract.

The current receipt includes the first/even Header and Footer positives,
related removal, original and reached Source refusal and retry,
independent rendering and the applicable F-X331/F-X333/F-X341 controls.
Independent implementation review and final installed Python, schema
and sprint checks retain their planned roles.

## Current historical evidence choice

The user approved qualifying F-X339 with rebuilt cases and keeping
the historical counts on 2026-12-14. The original 32 and reconstructed
17 observations retain their separate attributions and report identities.
All 22 acceptance rows remain required. The rebuilt fixtures must
preserve the documented inputs, owners and route distinctions that make
each acceptance assertion meaningful. The claim-Base comparisons,
current-source evidence, independent review and final sprint gates
retain their existing requirements.

## Current reconstructed Native cases and error order

The historical 32 original and 17 reconstructed counts retain their
separate attribution. Those exact historical inputs are unavailable. The current
independently constructed fixtures
use the documented physical parts, markup and callback observations
to test A1 through A22.

The final raw-read direction observes qualified reference names on
existing retained namespace scope. It keeps source part, range and
physical occurrence offsets. The graph scan uses the existing raw
source instead of producing a namespace-closed copy against the
Body budget. Early execution retains its previous error order. The
existing paid note identity reader runs on its established later
boundary and compares the exact admitted owner tuples before replay.
The earlier active Body test has zero note scans and zero paid
identity reads on refusal.

For the original graph, only an actual qualified signed numeric ID
establishes a reference edge. This preserves explicit signed IDs and
namespace shadowing. Original graph discovery skips unusable lexical
IDs, including an entity that does not resolve. Selected-slice
correspondence and actual copied-note import retain their existing
strict ID refusals. This distinction keeps a later original note's
untaken branch from masking an earlier active note's missing path.
The same saved source opens normally. The earlier refusal delivers
zero callbacks and preserves exact archive bytes. A valid retry
omits the unused branch and succeeds. A genuine reached import of
that note preserves the original raw ID refusal and destination
bytes.

Current exact controls include the standalone qualified Header
callback vector, a nested Endnote with physical opaque comment
anchors, all three graph routes, actual custom Footnote and Endnote
parts with the same numeric IDs, and both outside-reference orders
with a real retained section. The Header, Footer and note formatter
controls preserve their original physical callback locations. The
saved document independently identifies generated companion parts and
actual note IDs. Keep the final workspace, installed bindings,
comparative and native qualification on the integrated sprint result.

The exact final projection passed all 208 focused selectors, including
the earlier-note priority cases, valid same-instance retry and strict
reached import for missing, invalid and undecodable qualified IDs.
Its executable and result manifest SHA-256 is
`d3f91f677c1ffe28803e47e927345383526517b31a696b4065b10bf2da01b576`.
The exact all-targets and all-features strict Clippy receipt SHA-256 is
`fda22111fd6291e300f2b5ecb52e73a69b71aca3f6d4896a0ff60597f31e6af5`.


## Claimed local provider evidence

The 190 exact rebuilt integration selectors ran against the actual
claim Base `113ed678a30f3c9d7ad3409877e27269637e0b96`.
The predecessor had 161 semantic failures and 29 passing selectors.
The reviewed worker also ran those same 190 selectors among its 208
passing focused checks. This provides the current F-X339 local
provider checkpoint required by F-X352. Scope includes all three
Native routes, physical note and related-story ownership, opaque
comments, retry, and caller error and formatter correspondence.

The verified claim-Base receipt SHA-256 is
`e5d2b938450d33bbd6bbaa10f4c9c7c40b754b7d34ae6822876ac5fc1c9bda6b`.
The exact worker executable and result receipt SHA-256 is
`96c404aa3d686f3c79e06780b04f4aba95c40b64d9d08147eaf1b339a5601d3a`.
Strict all-targets and all-features Clippy passed on that worker.
The independent microscope pass 2 reports 0 defects, 0 smells
and 0 nitpicks.

The seven inherited mutations each had an observed named killer.
The secondary K6 paired sibling case survived, and the G7 table
case is the K6 discriminator. Independently restored tests exercised
physical tie direction, shortest depth, residual cycle reachability,
transitive transfer, kind and part authority, late-story draining,
sibling deferral, lexical scope slicing, actual source identity,
consumed contexts, the last original reference rule, a global
predecessor and actual nonempty orphan delivery. The distinct
same-instance failure and different-data retry remains paired with
the fresh successful result. The local progress record links exact
restore and outcome receipts, including observed secondary controls
that survived. The previous K8 equivalence disposition stands.

Keep the plan approved until the final integrated gate. The
installed Python, CLI and workspace, Word and schema, release-family
compatibility, deterministic hash and sprint-review checks remain
pending. No local measurement or historical observation substitutes
for those final checks.
