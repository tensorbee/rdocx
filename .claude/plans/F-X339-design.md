# F-X339, Evaluate loop variables inside notes and comments of a template range

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329, F-X331, F-X333, F-X341
**Test gate**: regression

Revision2 drafted by Codex agent `/root/contract_334` in a separate normal design phase after completed pass1. The INT adopts it as the canonical draft after reading its HANDOVER and full candidate. The private drafting phase wrote no prototype, product source, Cargo run, canonical plan, status or commit. This adoption changes documentation only. The additional dependency edges above are proposed for approval-time HLD14 alignment, not claims that those providers are approved or implemented. The registered size is retained, without retaining revision 1's unsupported line-count estimate.

## Evidence and revision boundary

The revision2 custody root `R2/` is `~/rdocx-temp-custody-20261112/s961-f339-design-1/codex-revision2-draft/`. `R2/INPUT-PINS.json` records the historical drafting read identities. These retained provider snapshots are historical inputs, not current provider approvals. Current sole provider contracts remain `.claude/plans/F-X333-design.md`, `.claude/plans/F-X353-design.md` and `.claude/plans/F-X341-design.md`, with their stated qualification requirements. Custody revision 1 is `~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md`, SHA256 `95b872d065993be703973ed642d9511fbedd569b80fbd1c6b28ba331d35191f1`. That folder has no HANDOVER. Its original partial report remains unchanged. The completed independent pass 1 is canonical `.claude/reviews/F-X339-design-contract-pass-1.md`, SHA256 `fc076e10b9ff82a029000dfb1cac503dbe08ccf3dc234f30a021590851d7dea2`: 2 defects, 1 smell and 5 nitpicks remain until revised-source evidence and independent review close them. This draft addresses their contract, not their execution status.

Current F-X341 revision 2 is pinned at `6053535ed977fd66d6a7cdf5b1833607aceae1e111d44cb252da4e8f02523040`, copied read-only to `R2/F341_current_revision2.pinned.md`. It supersedes the older `aec71446` research pin. F-X331 has actual integrated source `71b2cb7d` and LOCAL provider completion checkpoint `891151dac2a92dbace0c6641192fa4652d2ef3f8`. Current Native product pins are template `f8c1710f`, document `075a539d` and field `b8a94c86`, preserving F-X320 and the independently reviewed F331 escaped/Unicode/positional-slot fixes. Do not apply old full document `5b8af2cb` or old defective F331 field `d661d72e` over them.

F-X353 and F-X333 are not approved providers. F333 revision 4 is rejected historical evidence. The F353 designer's current unapproved allocation-event experiment is recorded in the historical `R2/F353_current_working_progress.pinned.md` and its drafting handoff: an exact-original-Source one-shot final catalog was too late, with actual second-wrapper-copy refusals before the catalog. The proposed replacement binds an internally minted allocation event to the actual Source and destination before charged copying. Its API, rename/copy-of-copy closure, Native integration and scan bounds are unsettled. No provisional API spelling, old raw-byte catalog, old part pool or successful partial unit group is adopted here.

`R2/RETAINED-49-OBSERVATIONS.json` preserves complete paired values for the original 32 N observations and the later 17 reconstructed observations. Original custody logs have 32 records, with the first prefixed by libtest text. The later 49-record carrier is `e69b4551`, with Base producer `1889da30` and rejected revision 1 composition producer `07ec3fbd`. Both caught-and-reported processes exited 0 despite D1/D2 outcomes. They are not revision 2 GREEN. Original G16 and other deleted-carrier observations remain attributed to the original reviewer, not newly reconstructed or executed here.

## Problem

Revision 1 assigns every newly allocated note the importing copy's bound scopes, then extends them from one global last-reference loop-name map for its origin note. The global map conflates different references and derives remaining names by slicing with `scopes.len()`. A physical copy can consequently inherit another reference's deferral, and an outside-loop reference can lose ordinary root missing-path refusal. G1/G1c, G2/G2r and historical G16 demonstrate D1. Existing successful G5/G5b renders change saved values, contradicting revision 1's compatibility claims, which is D2.

Actual current owners are `TemplateProgram` and its checked child programs at `crates/rdocx/src/template.rs:40-72`. `ExecutedBlock::Repeat` at line 216 currently has only source range and copies. Replay imports at line 2042, using the actual `NoteCopy` tuple alias at line 32. The generic importer appends a normal-note tuple at `crates/rdocx/src/field.rs:6248`, deduplicates source notes per import at lines 6147-6157, and discovers transitive references at line 6259. It also scans copied-comment dependencies at lines 6139-6146. Header/footer allocation tuples use zero IDs at line 6571 and are not normal notes. The original-note inventory uses actual kind, part, ID and owner at `crates/rdocx/src/document.rs:53269`, filtering `NoteType::Normal`.

The canonical note allocation drain at template lines 2860-2940 precedes copied-header replay at lines 2990-3060. Header replay can append more allocations. Revision 2 must drain every producer before final binding and callbacks. This is an unverified composition obligation, not a new reproduced finding. The existing generic seen-note set alone does not prove termination of template-driven recursive structural production.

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
| Import trace | One real repeat-copy invocation's checked selected Source, reference sites and actual dependency edges, plus its actual NoteCopy tuples. It is local to this import and contains no credit authority |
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

`TemplateNoteReferenceSite` holds the reference-site table fields above, including structural For sites and qualified current target. `TemplateNoteImportTrace` owns the current import's bound scopes, actual source sites/edges and tuple records. The concrete `TemplateExpansionWork` groups the existing allocation cursor, origin maps, bindings and structural edits with the new pending note contexts, staged note edits and copied-story cursor. Those are actual operation state used across collection, draining and final binding, not a forwarding wrapper or generic extension point. Source authority remains in the existing operation/lineage, separate from these keys. Final field names may be shortened without changing the data contract. No new public or crate-external symbol is promised, and no absent internal helper is called a semantic RED.

Scan qualified Word note elements and Word `id` attributes. Record every occurrence before identity deduplication. Do not make the general `fragment_note_references` helper return a new public shape or break its identity-unique callers. Namespace-closing wrappers may be used for reading, but their rewritten offsets are not offsets in authoritative source bytes. Match by checked source topology and qualified occurrence, with physical source order retained independently. Choice/Fallback text-box aliases have distinct physical occurrences and one checked lexical owner. Preserve and verify both rewrites.

### 3. Join to actual allocations, including copied dependencies

Place the template-specific trace in the existing template branch of the importer and wrapper. The proposed shipping edit list is `template.rs`, `document.rs` and a narrow template-only observation path in existing `field.rs`, plus the existing integration entrypoint. No new shipping file is needed.

At `template_import_repeated_blocks`, establish the current import's bound scopes and checked selected reference sites. In the existing importer, observe dependency edges from the actual selected fragment, each actual normal-note Source and copied comment dependency XML before the generic seen-note test discards duplicate scheduling. Resolve target parts through the existing actual fragment dependency resolver. Note kind and numeric ID alone are insufficient. Do not reconstruct an actual Source from equal raw bytes.

Record all actual normal NoteCopy tuples and edges for the import before resolving its contexts. Register the complete actual old-to-new identity batch first. An outer import may have already renamed a source ID, so use the current source key and checked occurrence, not a stale original ID. Join `(kind, source_part, old_id)` to that tuple's destination `(kind, destination_part, new_id)`. Header/footer tuples with zero IDs enter the story queue, never the normal-note map. Every actual normal allocation must have one accounted reference route. Missing correspondence is an internal implementation failure, never permission to replay an origin's root execution or exclude a supported input.

Comments remain opaque template text. They introduce no For sites and no callback owner. A dependency reached from a copied comment uses that real import's bound context, with no names parsed from the comment text. An original comment-owned reference is an ordinary root source reference for original-note policy. This distinguishes an opaque original owner from a newly allocated dependency. It preserves the earlier research's root policy for originals while making the allocated-copy transfer explicit. This clarification is proposed and unverified, not an observation or an extension making comments template owners.

A concrete proposed comment-dependency fixture has two plain body range items, no body scalar, comment text `comment {{ item }}` and one qualified reference from that comment to normal note `{{ item }}`. With root item ROOT, the calculated expectation is three verbatim comments and three normal-note scalar callbacks: original ROOT, allocated one and two. With root item absent, the original opaque-comment reference requires ordinary root refusal and zero callbacks. Admission, dependency copying and these values are unverified. First prove the fixture enters the existing supported source path, and keep actual schema/native qualification distinct from parser acceptance. A nested note/endnote containing a copied comment must preserve the same literal comment text without adding a Comment callback location.

An original checked header/footer runs its own program in root scope. A copied header/footer also starts at root, then its own For binds its own variables. Do not give its notes a body's `group` stack merely because the body caused that header part to be copied. Note allocations caused by the header's own repeat are a separate real import with that header's actual bound scopes.

### 4. Closest remaining context and deterministic ties

Inside one import, several actual references may map to one allocated note. Select the candidate with the shortest remaining For stack. A direct reference with no remaining loop dominates a deeper reference even when the direct reference occurs later. Among equal-depth candidates select the earliest canonical physical source reference route. A route begins at its actual importing reference and follows concrete dependency reference sites, never a hash-map iteration order. When the same physical dependency site is reached by different parents, the earlier complete source route breaks the tie. No names are unioned.

For original owners use the same rule with the complete lexical reference chain rather than a copy-relative remainder. Root entry references have depth zero. Original normal notes in components unreachable from any checked root/comment entry retain ordinary root preparation, including cyclic orphan components. This avoids inventing a lexical binding solely from an unreachable cycle. Qualified references in unused header parts do not create new template owners by scanning every package XML part indiscriminately.

The concrete prototype proposal is a deterministic operation-local graph resolver: collect each actual source node/edge once, process canonical source order, propagate candidates by nonnegative added For depth, erase repeated note identities from provenance routes, and bound relaxation to the number of actual graph nodes. Store one winning context for each actual import destination, separately from original winners. Charge/check traversals under the existing operation discipline and instrument node/edge visits. Candidate vectors contain structural For identities, so equal names cannot collapse scope.

**Unverified algorithm obligation:** the bounded relaxation and cycle treatment have no prototype proof. An extra-relaxation challenge must prove a winner cannot change after the declared bound. Equal-depth fan-in and zero-edge cycles must not make predecessor pruning discard an eligible earlier source route. If the simple proposal fails, revise the private algorithm while preserving the closest/earliest observable contract. Do not turn the failed prototype into an unsupported-input or differing-context refusal. No asymptotic or timing acceptance is claimed here. A contract review cannot approve this section by counting its headings.

### 5. Deferred originals and retained intermediate notes are rendered, counted and formatted

Append deferred Scopes only for the chosen remaining For sites, in lexical order. The existing `deferred_expression` rule at template line 1231 distinguishes a named deferred variable, an unavailable implicit property and an available nondeferred root/outer property. Preserve that distinction, including repeated names and invalid known intermediate types. Do not blanket-defer every unknown expression in an active copy.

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

Original N1 retains its calculated two body scalars plus original and two copied note scalars, count5. N5 retains its historical expected count15, including original and outer intermediate note callbacks. These original32 expectations are proposed invariants for revision2 and still require execution. No alternative fixture substitutes for them.

### 6. Common structural drain, late headers and checked publication

Replace the one-time note drain with a common operation-local drain used after every structural producer. Preserve discovery/allocation order, tuple identity and existing first-copy/bookmark policy. The work phases are:

1. Prepare current checked sources after normalization and original raw-scalar refresh, preserving original callback locations. Build reference descriptors and original winners before original note evaluation. Validate all root paths/numbering as the existing flow requires.
2. Evaluate roots without a formatter. Record real Repeat scopes. Replay root structural programs in the existing order. Each import supplies its complete trace and contexts. Register batches before replaying any allocated normal note.
3. Drain new normal notes and story tuples. Resolve each normal note's current physical owner by actual kind/part/ID, then evaluate its original AST in its own bound-plus-remaining context. Consume the destination context once. Further repeat imports enqueue new records. Keep normal-note structural edits staged until all structural producers have been drained, so later imports still have the checked unexpanded note topology needed for actual reference correspondence.
4. Publish body/header structural edits needed to discover current copied story owners. Preserve F341's skip only for disappeared headers/footers, not normal notes. Process each new actual copied story through its own root program and source. Its repeats may import notes or more stories. Invoke the same drain again, until allocation and copied-story queues are quiescent. There is no first-allocation-vector snapshot treated as complete.
5. Publish staged normal-note structural edits using reacquired actual identity/owner mappings and authoritative Sources. Appended notes may move byte ranges, so saved offsets are not write authority. Build and validate the complete expanded owner/execution correspondence before assigning the user formatter. Check all contexts consumed, bindings complete and physical owner/item/child correspondence, without invoking callbacks or reserving the same work twice.
6. Assign the formatter once and format in existing final physical owner/scalar order. Preserve original paragraph location and `TemplateFormatContext.path/occurrence`. Finish through the existing staged validation/reopen and document commit. Drop every operation-local context, graph and trace on failure or completion.

F341 revision2's unnamed tagged header/footer removal and redundant relationship retirement remain its policy. Do not garbage-collect notes because a header disappears. A positive late-header fixture uses two body range copies with a Loop bookmark and a header REF that forces a copied header, the header's own `for item in header_items` holds only a note reference, `header_items:[H]`, and the note is `{{ item }}`. No body/header scalar exists. The proposed result is the original empty note plus one H note from each of two actual header programs, count3, with every late note bound before formatting. A zero-body variant that still structurally replays the original header before it disappears retains that actual orphan allocation: expected original-empty plus orphan-H, count2, while removed-header callbacks remain zero. These are unverified ordering discriminators. Any difference requires tracing actual allocations and preserving F341/Q2 policy, not silently dropping retained notes or re-pinning a count.

Static note-dependency cycles and recursive structural production are separate. The importer already deduplicates static dependencies per import. Context propagation must terminate on admitted static cycles without blanket cycle refusal. A note whose own repeat keeps producing fresh copies can exercise a different termination boundary. Actual Base and candidate observations and existing work enforcement are unverified. Do not assert that `seen_notes` proves renderer termination, invent a new budget, or claim a native result. Any actual new defect is reported to INT with proof.

### 7. Preserve provider credit and Source lineage

The import trace observes existing Source authority, it never grants any. Preserve actual `Arc<ScopedWordSource>`, canonical physical Field owner lineage and current package-Arc joins through body, comments, notes and all late copied stories. No raw-byte equality fallback or generic-source reconstruction may borrow another Field's allowance. Future F353 must mint its approved actual allocation authority before the first charged clone, including late allocations, with once-only consumption and sticky refusal. No assumed one-shot final catalog, allowance increase, caller-supplied ordinal or first-batch completeness exception is allowed. Its callable API remains a provider approval blocker rather than a fictitious signature in this plan. There is no dependency from F353 back to F339.

### Semver and release-facing behavior

No public signature changes. This is a patch-level behavior repair with intentional changes to existing successful renders. Copy-local lexical variables and implicit item properties take precedence over root values. G5, root item ROOT, previously renders all notes as `note ROOT`, the intended result is original `note ` and copies `note one`/`note two`, count5. G5b, root title TITLE and item titles A/B, previously renders all notes as `note TITLE`, intended original `note TITLE` and copies `note A`/`note B`, count5. Their formatter payloads change accordingly.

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
| Copy context versus original | G1 outside missing refuses, G2 both orders each visible copy correct, G16 outer ROOT versus inner values | Existing lexical grammar and binding D1 ruling, current actual NoteCopy path | A14/A15, revision2 unverified |
| Original/orphan retention | Never delete normal notes to simplify binding. Every emitted scalar counts and reaches formatter | Adopted Q2/Q3, F329 pinned originals and actual final inventory | A1/A2/A6/A16 exact values/counts, unverified |
| Zero items and typo | Original deferred unknown is empty, active final typo still refuses, known root tags remain | Adopted Q4 and current deferred_expression | A10/A16/A17, unverified |
| Successful output changes | G5/G5b plus closest/tie original/orphan examples | Binding D2 acceptance, explicit Semver choice above | A12/A16/A22, old pairs retained, new pairs unverified |
| Normal versus non-normal note | Kind/part/ID required, separators/continuations not owners | template_note_identities, document53269 onward | A18, unverified |
| Namespace and checked source | Qualified Word elements/ID, aliases and shadowing, stable child identity, no synthetic offsets | Existing namespace helpers and Source operation ownership | A7/A18/A20, unverified |
| Structural/formatter boundary | No new note or header allocation after graph/binding closure and before formatting, callbacks do not run on missing-path/context preflight refusal | Existing transaction boundary, proposed common drain, current F3416053535e | A19/A20, unverified |

No numeric/unit/default/None policy is introduced. JSON truthiness, scalar leaf validation, filters, missing-path error classes and formatter run-property validation remain existing contracts. This draft does not claim imported schema validity merely because XML parses. Unknown markup retains existing source preservation, with final applicable schema/native qualification outstanding.

## Dependency readiness

The proposed formal order is F329 -> F331 -> F353 -> F333 -> F341 -> F339. F329 and F331 actual LOCAL checkpoints are available. F353/F333 remain unapproved and F341 remains draft. Dependent draft research is allowed, but F339 is not approval-ready until required provider contracts are approved, and cannot be claimed until actual dependency completion/ancestry is proven. Approval must align HLD14's dependency field with this chosen order. Do not introduce an F353/F339 prerequisite cycle or substitute rejected F333r4 into an actual predecessor claim.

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
| A17 | Normal note A -> B, B own loops, duplicate direct/dependency reachability | Actual source IDs/parts mapped to actual new tuples, no root fallback. Retained intermediates count. No union | Three routes | Trace-backed graph fixtures, unverified | Final union |
| A18 | Custom parts, aliases, foreign same local name, same ID across kinds, separators/continuations | Qualified exact identity, non-normal notes untouched, every physical alias rewritten | Three routes | Namespace/identity discriminator | Schema/source preservation union |
| A19 | Header/footer own loops, late copied-header note loop, zero/false section removal | Header root context independent of body, late notes all bound. Proposed count3 positive and count2 disappearing-header fixture, retained actual orphans | Three routes and first/even/footer variants | Concrete late fixture plus F34144 and A11/A12 controls | Actual provider/final union |
| A20 | Actual Source and formatter staging | No manufactured authority, grants before charged copy via approved353 protocol, graph/binding errors before callbacks, all contexts consumed | Native/source operation | Source owner/trace counters, late allocation and malformed-path controls | Provider source/work union |
| A21 | Comments nested in notes, endnote nested route, notes reachable through comments, static cycles | Opaque comment text, original comment dependency root policy, allocated dependency's actual import context, finite static-cycle handling and exact counts | Three routes | New concrete fixtures, all unverified | Admitted schema/native union |
| A22 | Repeated independent render and refusal/retry | No leaked context, same fresh result/count/callback order, input unchanged on refusal | Native and Python final | Operation-local state probe | Installed Python final |

All A rows are required. New calculated expectations are not observed passes. Numeric new IDs assume the explicitly defined minimal fixture, while custom-part/combined cases must pin the actual reviewed allocation vector before adoption. Do not weaken a source route because a prototype hits internal correspondence errors.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Original32 plus retained reconstructed17 | Exact original inputs and route labels | Historical values retained for attribution, repaired D1 expected rows explicitly replaced | Dropping old acceptance or inventing recovered carrier |
| G1/G1c plus root available | Reference before/after range, zero/one/many | Outside missing remains error, available ROOT versus per-copy values | Last reference or union driving every note |
| G2/G2r and direct after deeper | Same origin, different deeper contexts | Independent visible copies, closest remaining candidate wins | Global scope slicing, blanket conflict guard |
| G16 and repeated name | Outer direct plus inner reference, same name shadows | Exact table values/counts and ordinary outer missing refusal | Deferred inner name hiding an active error |
| Equal-depth item/node sibling order | Retained original and orphan, root RI/RN | Explicit 8-callback table | Union, dropped orphans, unspecified tie |
| Reference-only box versus scalar box | Both checked aliases, DrawingML/VML, row/cell nesting | Reference-only works, G4d/G4e retain F338 attribution | Excluding all text boxes or silently repairing another story |
| Graph and opaque comments | Direct/indirect duplicate edges, custom parts, static cycles | Exact actual tuple mapping, no comment interpolation | Origin-ID-only keys or all-allocation root replay |
| Late header and disappearing header | Root header own For, body copied header, F341 removal | Drain to quiescence, all retained normal callbacks | First allocation snapshot, discarded orphan bindings |
| G5/G5b and identity/custom formatter | Successful Base/prototype pairs | Disclosed new copy-local payloads | False output-equivalence claim |
| G10c/d/e | Empty child and outer plain/scalar content | Known F352 refusal remains explicit, outer-text case still correct | Pretending outside finding fixed or deleting its control |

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
| Future design prototype, unverified | regression | Exact retained49 plus all D1/D2/S1 and new graph/late-header fixtures, Base and revised standalone/composition | Actual caught outcomes versus assertions kept distinct, complete source/config/artifact/log identity |
| Claim/local scoped | regression | New asserting test on actual completed providers before source repair | Genuine old-source semantic RED, not missing API/compile failure |
| Local scoped | regression | Fixed asserting matrix and F329/F331/provider controls | Exact values, IDs, retained counts, callback payload/order and atomic errors |
| Local scoped | negative controls | Original K1..K7 refreshed by actual source applicability, K8 equivalent disposition retained, new controls below | Real named assertion or value mismatch and exact restore, no invented kill counts |
| Local scoped | source/work | Actual qualified site scans, trace-to-tuple join, graph bound, Source lineage, context queue and callback frontier counters | No source/value equality authority, no hidden unbounded retraversal or duplicate processing |
| Local scoped | risk rider | Scoped check, fmt, strict changed-crate clippy, prose/adapters and independent microscope | Exact source and required zero defects/smells/nitpicks |
| Unfinished design evidence, unverified | regression | Revised standalone integration/regression and final proposed-composition per-case comparisons from interrupted pass1 obligations | No inherited pass from v0, old partless cut, rejected333 or changed current tests. Schedule with INT when actual revised source exists, not per command invocation |
| Final sprint union | regression/oracle | Full integrated workspace/CLI, installed Python template consumers, hash harness and applicable source/schema/native/three-host union | Actual final source, no worker rerun of broad suites merely for paperwork |

Required negative edits retain original K1 origin replay, K2 root originals, K3 no remaining deferral, K4 last-copy scopes, K5 no endnotes, K6 skip child programs and K7 skip emitted deferred scalar. K8's dropped legacy arm remains equivalent unless a concrete new route proves otherwise. New precise edits are: restore last-reference origin map, union sibling names, slice by Scope length, ignore closest/direct candidate, reverse earliest tie, ignore part/kind, omit transitive trace, omit post-header drain, skip retained orphan callbacks, replay a context twice/leak it across operations, and discard actual Source authority. Each must have its specific A-row killer. Graph/cycle and provider mutants remain unperformed and cannot be assigned historic counts.

Preserve all 49 old observations and the original32 provenance even if the revised matrix adds routes. Original G16 and G8/G10/G11b/G12/G12b remain separately attributed to the partial reviewer until the exact replacement fixtures are actually run. The unenumerated eighth extra shape in the old phrase "8 legs" is not invented. `R2/RETAINED-49-OBSERVATIONS.json` is an evidence index, not a second plan or tracker.

No Cargo or prototype is executed for this draft. When a source slot is granted, use fresh own `/private/tmp/s961-*` exports, one exclusive target per physical tree, explicit manifest/cwd preflights, Rust1.97.1 first on PATH then pinned oracles/Python3.12, locked/offline/jobs2, stack8388608 and consistent semantic opt-level1 if authorized. Preserve each Base/candidate/configuration identity. Do not rerun the four already-stalled LibreOffice controls as a speculative local substitute. Existing broad observations require exact current input/profile/per-test applicability before reuse.

## HLD impact

- `docs/hld/10-bindings-spec.md`, template paragraph. Proposed replacement/addition: "A comment is not a template owner. A comment copied with a range keeps its text and tag spelling verbatim. A normal note copy evaluates in the bound lexical scope of its actual source reference, with only deeper unexpanded For variables deferred. An outside-loop reference retains original root resolution and ordinary missing-path refusal. When several references in one copy reach the same normal note, the closest remaining loop context wins, then the earliest concrete source reference route. The original normal note and unreferenced intermediate copies remain in the package. Their emitted scalar tags pass through the existing formatter and occurrence count, including empty text for deferred variables or unavailable implicit names. Available nondeferred root properties still evaluate, and an active copy's missing path still refuses without publication. A retained original uses its closest original source reference and never supplies a copied note's deferral. Existing successful renders can therefore change from root values to copy-specific values."
- `docs/hld/14-development-backlog.md`, F339 body and dependency field at approval. Replace the incorrect statement that comments are evaluated as root programs with: "Normal footnote and endnote copies inherit their actual reference's lexical iteration context. A normal note also referenced outside loops retains root evaluation for that original owner. Comments are not template owners, and their copied text and tags stay verbatim under adopted Q-F339-1. Retained originals and intermediate notes remain formatted and counted under Q-F339-2/Q-F339-3. Pin nested notes, comments and endnotes, physical reference owners, zero items, and changed successful root-shadow outputs. Existing successful output changes are intentional and disclosed in HLD10." Align the proposed provider order and preserve the intake/Q50 provenance. Any heading/title normalization belongs to the INT's existing shared records, never a new F-ID.

No HLD04 intent change is planned. Its scoped Source/copy-preservation discipline is a required constraint. If the prototype needs a contrary packaging policy, revise this contract before implementation instead of silently editing an unlisted HLD file.

## Risk routing

| Trigger | Reading and obligation |
|---|---|
| Shared semantics across consumers | Differential-testing composition guidance, exact Native routes and final installed Python agreement, with root/original/copy lifecycle and callbacks |
| Grammar, scope, empty collections | Zero/one/many, explicit/implicit properties, shadowed names, same-note reference order, active error versus deferred orphan and source topology |
| Parser/serializer and XML source | HLD04/HLD06 source preservation and qualified names. Trace all alias/part/ID joins, preserve unknown XML and original Source authority, no new broad XML validator |
| Checked Source and copied Field ledger | Future approved353 per-allocation grant before charged clone, exact physical keys, sticky/refusal and once-only behavior. No budget increase or other-Field borrowing |
| Operation-local data and bounded graph | Instrument actual scanned nodes/edges and queue events, prove cycle/late-producer closure under real source. No constant counter standing for unvisited work |

No public numeric, trait/generic/crate/module/feature or binding signature change is proposed. A provider's proposed public event API is owned and reviewed by that provider, not approved through this consumer draft.

## Hash harness

Expected unchanged by F339 relative to its actual predecessor, since no sample renders a template. The 49-entry baseline remains `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb` and is never re-recorded. Old fix/comp49 matches and the pass1 actual composed hash match retain their exact old sources. They do not qualify revision2, current F331 or a future353/333/341 composition. The 49 semantic observations above are a different inventory from the 49 hash-harness entries. Final integrated qualification and any other story's declared reviewed delta remain with the INT.

## Implementation checklist

- [ ] Complete the actual revision2 prototype, bounded transitive/reference graph, cycles, queue and Source trace before calling the design verified.
- [ ] Obtain independently reviewed approved353/333/341 contracts and align HLD14 dependencies/comments at339 approval. Re-pin actual integrated providers and ancestry before claim.
- [ ] Preserve original32 plus later17 observations and actually run revised D1/D2/S1 and proposed count/payload fixtures, with real Base/prototype producers.
- [ ] Add top-level asserting regression, actual predecessor RED, then implement private reference contexts and actual tuple join with no origin-map fallback.
- [ ] Complete all original/new mutants, graph/cycle/source work controls, exact restoration and local scoped checks. No unverified kill counts.
- [ ] Update exactly HLD10/HLD14 as reviewed and retain all intentional successful-output deltas.
- [ ] Obtain independent contract and implementation microscope until0defects0smells0nitpicks. This designer cannot supply either verdict.
- [ ] Prepare/integrate only through the workflow. Keep final CLI/workspace/Python/hash/schema/native/three-host acceptance pending until actual integrated union.

## Contract closure and review-finding disposition

| Finding | Revision2 design response | Evidence status |
|---|---|---|
| D1 | Actual reference sites, actual current NoteCopy join, separate original/copy policy, remaining For identities, closest/earliest and complete drain | Designed, actual prototype/graph/cycles/all promised routes UNVERIFIED, fresh independent closure required |
| D2 | Exact G5/G5b and new orphan/tie pairs, truthful Semver and HLD10/release-facing disclosure | Contract wording corrected, revised-source pairs UNVERIFIED |
| S1 | A7/A19 explicitly include reference-only DrawingML/VML, header-own loop and body-around-cell, with locations and alias closure | Old observed values retained, revised source UNVERIFIED |
| N1 | Top-level integration test in existing entrypoint, no fictitious mod tests or new binary | Design corrected, no code written |
| N2 | Formatter consumer includes originals and orphans, empty payloads and exact count tables, actual mutable carrier signature | Design corrected, revised callback executions UNVERIFIED |
| N3 | HLD10 covers zero copies, unknown implicit names, available root tags and actual outside-reference root behavior | Proposed wording, not canonical or executed |
| N4 | HLD14 comments correction listed, nested endnote/comment/dependency fixtures required in A6/A11/A21 | Proposed approval alignment and tests, UNVERIFIED |
| N5 | Actual F320/F331 content and LOCAL891151da pins, current3416053535e, unapproved353/333 distinguished | Read identities verified, actual final composition UNVERIFIED |

Public operations and ownership are concrete, with no added public shape. Bindings keep their existing input/default/error contracts. The crucial technical closure blockers are the actual reference graph and bounded cycle selection, transitive/source correspondence through delayed note publication, copied-header late queue and provider Source credit timing. A complete template and answered rulings do not discharge them. No new confirmed finding is asserted by this private phase.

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
| Closest/earliest retained-original/orphan tie and allocated comment dependency clarification | A16/A21 | INT design recommendation in this private revision, explicit and unverified. Must be reviewed with the named fixtures before approval |
| F353 event API and source/work closure | A13/A19/A20 | Provider design still unapproved and evolving. No invented callable API, no339 prerequisite cycle |

Canonical normal design draft only. A different actual author must perform the future independent F339 contract review. No approval, claim, LOCAL provider completion or final acceptance is claimed.


## Retained evidence paths, Q-S961-INT-456

INT adopts current contract pass1 N1 and names the exact R2 custody root and retained filenames above. Historical provider read snapshots remain separate from current sole provider contracts. This corrects evidence location only. All actual graph, source, provider, prototype and final qualification remains pending. The49 semantic observations and49 hash entries remain distinct.
