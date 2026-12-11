# F-X391, Resolve ordinary tracked note owner removal with actual custody proof

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: none
**Readiness**: approved sole contract after independent full pass1 fc69921a, 0 defects and 0 smells, and bounded Q226 correction review with 0 defects, 0 smells and 0 nitpicks. Root adopts Q143 under the standing user ruling. The S96.1 approved-story implementation ruling in WORKFLOW.md permits a normal claim after the current comparison/revision source lease is released. Original-contributor, native deletion and every final qualification remain pending.
**Test gate**: regression

## Problem

The current resolver obtains definition-retirement units only from physical B custody markers in `crates/rdocx/src/comparison.rs:5157`. `crates/rdocx/src/revision.rs:632` removes those proven definitions before rendering retained note stories. The ordinary renderer still protects the final paragraph at `revision.rs:2808` and `revision.rs:2828`. An ordinary Word tracked insertion has no created-part or comparison-marker provenance. Treating its revision metadata as a synthetic B/N unit would conflate two different authorities.

Q-S961-INT-143 and intake N06/N07/N08/N09/N10/N13/N14/N16 require a separate ordinary owner-removal contract. PR452 hand-built paragraph-mark cases are donor evidence only. One newly created Root Word16.115 no-mark insertion now has independent finite factual qualification and Q223 correction. The contributor original remains unavailable and separately required. This revision proposes a closed source grammar for review, with no current-source RED, product execution or general native approval.

## Spec reference

- `docs/hld/03-architecture.md`, staged package publication, physical source and owner identity, existing footnote custody lifetime.
- `docs/hld/04-opc-and-packaging.md:2000`, normal-note identity, preserved raw records, physical reference closure and part-removal rules.
- `docs/hld/10-bindings-spec.md:3310`, ordinary selectors, positively bound marked units, actual pending work, public errors and immediate-input atomicity.
- `docs/hld/12-testing-strategy.md`, source-bound old/fixed regressions, Native and installed consumers, original F-X287 native and final qualification.
- `.claude/plans/F-X287-design.md`, Q-S961-02, Q28/Q29 preservation, original45A/14G and current all-normal-owner/reference lifetime.
- `.claude/plans/F-X272a-design.md`, Q28 and Q29 dispositions. Neither supplies ordinary created-part authority.

## Approach

This is the approved design contract. Implementation and final qualification remain unexecuted. The closed grammar below is a deliberate bounded ordinary-resolution policy. It is not a theorem reconstructing original creation history from revision markup. Any byte-identical immediate input receives the same policy regardless of how it was produced. Whole-owner authority remains operation-local and supplies no original part-presence bits.

## Qualified factual premise

Root's Word16.115 build16.115.26110837 native packet and independent report d427f634 establish one ordinary inserted note shape without a tracked paragraph mark. Actual input has body ins id0 containing reference1, note1 with pPr/pStyle FootnoteText and ins id1 containing a styled footnoteRef run, a space text run and a fixture-text run. The note paragraph carries w14:paraId/textId and w:rsidR/rsidRDefault, the final text run carries w:rsidRPr, and the insertion carries w16du:dateUtc beside ordinary w:id/author/date. Those names were observed without exposing author values. Reject All removes the normal owner/reference but retains the part and special notes. Accept All unwraps insertion markup and retains owner/reference/text. Both keep Track Changes enabled. This is finite actual native evidence only.

Q223's original two-space summary error remains immutable. Active erratum e39213b5 binds actual qualified w:t values to one leading space. Exact earlier extraction mechanism remains UNVERIFIED. Early acceptance before save flush remains historical, not final output. The original contributor package required by N08/N16 remains unavailable. Root's new native package does not acquire that identity or close the original final qualification.

## Concrete proof and callable closure

Use the existing comparison.rs FootnotePart, FootnoteOwner and FootnoteReferenceSite for part/owner/reference admission at4044 to4393. Use the existing revision.rs XmlTree and RevisionMetadata, actual qualified namespace context and scope.matches at1172. Do not add a new parser, module, generic, public API or persistent metadata. Reuse the existing package part Arc by cloning its Arc only, not copying a whole story to create proof.

Proposed minimal internal types in revision.rs:

```rust
pub(crate) enum OrdinaryNoteGrammar {
    ParagraphMarks,
    TrackedReference,
}
pub(crate) struct OrdinaryNoteShape {
    pub(crate) grammar: OrdinaryNoteGrammar,
    pub(crate) addition: bool,
    pub(crate) revisions: Vec<(Range<usize>, RevisionMetadata)>,
}
impl XmlTree<'_> {
    pub(crate) fn ordinary_note_shape(
        &self,
        owner: Range<usize>,
    ) -> Result<Option<OrdinaryNoteShape>>;
}
```

The method uses the exact part-relative footnote owner range, requires a previously qualified normal note tree, and checks every element, attribute and inter-element gap within the owner. It returns None for a well-formed unsupported shape, not an invented refusal or successful removal. Existing source/XML/namespace errors remain actual errors. No selector is applied while discovering the shape. Distinct physical revision ranges stay distinct even when id/author/date values repeat.

In comparison.rs revise the proposed OrdinaryFootnoteOwner to carry `part: String`, `id: i32`, `source: Arc<Vec<u8>>`, `owner: Range<usize>`, `shape: OrdinaryNoteShape`, `references: Vec<FootnoteReferenceSite>`, `reference_revisions: Vec<(String, Range<usize>, RevisionMetadata)>`, and `selected: bool`. Exclude positively bound marked owners independently of selection. A legacy orphan B/N never becomes a binding. Require normal omitted/explicit-normal type, actual i32 identity and existing valid relationship/content type. Metadata alone cannot discover an owner.

`ordinary_footnote_owners(document, marked, scope)` keeps its private comparison.rs callable contract. It combines the shape with zero/one actual qualified external references and every applicable wrapper metadata record. A reference wrapper of another direction, unwrapped reference, unsupported ancestor, shared reference or retained substantive node makes this owner unavailable to the new whole-owner route. Every actual wrapper to the containing paragraph must be admitted and same-direction, not merely the nearest wrapper. Extra qualified Word footnoteReference nodes for this id in discovered story source but outside admitted sites, including opaque containers or excluded note/endnote story positions, also block this proof. They cannot disappear by omission from footnote_reference_sites. Foreign QName lookalikes stay opaque and never supply a reference or anchor. Retain all current dangling/duplicate/special-owner validation errors before any new proof decision.

Apply actual scope.matches to every distinct note and reference revision occurrence. selected is true only when the nonempty complete set matches. Equal author, timestamp or id is not a grouping heuristic. A body wrapper shared by multiple ordinary references is resolved once by the existing renderer, never counted once per proof. New retirement counts only actual note-part revision elements physically removed. Body/header/footer wrapper counts continue to come from their real story renderer.

## Closed grammar common to both routes

The following table is exhaustive for newly removable ordinary owners. Anything not admitted explicitly makes the new proof unavailable and leaves the existing ordinary route, including its current error or successful result. This is a bounded supported domain, not silent normalization of unsupported payload. Invalid source still fails its existing source checks, rather than becoming benign unsupported input.

| Component | Admitted shape and ownership | Unsupported near twin |
| --- | --- | --- |
| Part/root | Existing valid footnotes relation/content type and qualified w:footnotes root. Root namespace attributes, raw root records, special/unknown owners, root whitespace/comments/PI are outside the owner and remain byte-exact | Duplicate/missing part relation, invalid content type or reference identity keeps existing error |
| Owner | Qualified normal w:footnote with one signed-i32 w:id and optional w:type=normal. Namespace declarations are lexical context. No other semantic or foreign attribute is ignored | Empty/unknown/special type, invalid/missing id or unknown owner attribute does not authorize removal |
| Owner children/gaps | Only direct qualified w:p children. Outside admitted child elements only XML whitespace is allowed inside the owner | Table/control/drawing/foreign element, comment/PI, nonwhitespace raw gap or CDATA outside scalar text blocks new proof |
| Paragraph attributes | Only namespace declarations, w:rsidR/rsidRDefault/rsidRPr and w14:paraId/textId in their actual qualified namespaces. Optional values require the source's finite hexadecimal lexical shape. They are owner-local passive metadata, not authority | Foreign attributes, unbound prefix, duplicate attribute or other semantic attributes block new proof. Prefix spelling never supplies the namespace |
| pPr | Optional once and first. Empty or only one w:pStyle with actual w:val, plus optional w:rPr for the mark route. No r:id, section/numbering, raw extension or property change | Unknown/foreign properties and relationship-bearing properties block the new whole-owner proof, while preserving current ordinary resolution |
| Content revision | Direct paragraph w:ins or w:del with actual qualified RevisionMetadata, one common direction and no nested revision. Known attributes are w:id/author/date, namespace declarations and optional correctly bound w16du:dateUtc | Move/property-change revision, mixed direction, missing modeled metadata, unknown attribute or nested wrappers blocks new proof |
| Revision attributes | Parse/validate through current metadata/namespace rules. w:date controls DateRange selection only as current scope.matches defines. dateUtc is passive producer metadata and never substitutes for date. No equality of dates/authors is required for a full All selection | A matching foreign author/date/id is never revision metadata. Missing/invalid date does not become a DateRange match |
| Run | Only direct w:r children inside content revision, with optional w:rPr first and the scalar children below. Allow source-local w:rsidR/rsidRPr/rsidDel metadata and namespace declarations only | Field, hyperlink, control, drawing, object, nested revision or unknown run child/attribute blocks new proof |
| Run properties | Empty or unique qualified rStyle, b and i scalar children, with only their normal finite w:val attributes. Parse existing style/on-off lexical rules. Keep exact bytes on the retaining route, including absent versus explicit empty rPr | Other known properties are outside this bounded initial proof, not silently dropped. Opaque/foreign/property-change/relationship payload blocks new proof |
| Scalars | Qualified w:t in insertion, w:delText in deletion, with optional xml:space=preserve/default and no children. Qualified empty w:tab and w:br with existing finite type/clear values may occur inside the wrapper. Exactly qualified empty w:footnoteRef is permitted in the indicated marker position | Raw foreign text, arbitrary general-reference declarations, malformed attributes, unselected/untracked scalar or another reference element blocks new proof |
| Markers/ranges | No bookmarks, proofErr, comment range, permission or move range markers inside the new removable owner | Even zero-width markers are not presumed wholly owned. Crossing and contained opaque endpoints both decline this proof |

The run-property restriction is deliberate source-chosen conservatism, not a claim that Word forbids other properties. Required broader imported cases that fail this proof remain their existing ordinary behavior and explicit future contract qualification. Do not describe them as accepted whole-owner removal. The contributor original and native deletion remain separately pending oracle obligations. Only an explicit reviewed plan revision may expand this grammar.

## M, paragraph-mark owner

Require one or more direct paragraphs, each with exactly one qualifying paragraph-mark revision in its pPr/rPr. The mark must be insertion or deletion and match the one direction of every content wrapper. Other children of the paragraph-mark rPr are limited to the same finite formatting children above, with no other revision or opaque payload. Every substantive paragraph child after pPr is a same-direction direct content revision containing only the admitted run/scalar grammar. Empty content is allowed only with a real qualifying mark. No untracked run can hide behind an empty pPr or a zero-width marker allowance.

Collect the actual mark and every actual content wrapper occurrence. The complete source proof, not equality of authors or a token, permits whole selection. A tracked footnoteRef may occur at most once in the first paragraph, with no foreign same-local surrogate, but is not necessary because every paragraph mark itself carries the proposed whole-owner authority. This is the source-chosen donor-mark policy, not the newly observed native no-mark shape. Explicit insertion and deletion positives and unsafe twins remain required local tests.

## N, no-paragraph-mark owner

Require exactly one direct paragraph, no paragraph-mark revision and no untracked substantive child. Its optional pPr is empty or exactly pStyle. Require one or more nonempty same-direction content revision wrappers and exactly one footnoteRef across their admitted runs. The marker must be in the first substantive run, alone except optional rPr/rStyle, and its wrapper must be selected along with every text wrapper. All text/tab/br payload must lie inside the same-direction wrappers. The complete paragraph/owner shell is classified by the table and has no retained opaque/property/range payload. Merely finding a footnoteRef under any insertion is insufficient.

Insertion is backed by the one observed Word case. The deletion mirror is an explicitly proposed source-based ordinary policy, using existing Deletion/delText and remove-content semantics, without claiming it was observed in Word. It requires its own old/fixed regression and final native oracle case. Zero external references may qualify only through this complete same source proof, never absence alone. One reference requires matching selected wrapper direction and complete admitted actual ancestry. More than one external reference declines the new proof, preserving shared-reference behavior.

Near twins: untracked footnoteRef, a second marker, marker in a later run, untracked empty or nonempty content run, foreign footnoteRef lookalike, unknown properties, arbitrary producer attribute, nested control/hyperlink/field, mixed revision directions, mismatched reference direction and unselected wrapper all decline the new proof. Ordinary current resolution then decides the result. Do not weaken retained-owner final-paragraph guards to force a positive.

## Transaction and physical count order

The only external resolver entry remains revision.rs566. Preserve current preparation, validate_footnote_custody and footnote_work_pending errors first. Discover ordinary proof from that admitted immediate input, retaining any new Result without prematurely returning its error. Render the main story with its existing errors before consuming that Result, then perform existing marked retirement and disjoint ordinary retirement before generic note-story rendering. Existing malformed-source validation already runs first. A well-formed unsupported grammar produces None rather than a new early failure.

Both removers must share one removal publication batch over the original note-part coordinate space: collect disjoint ranges and actual note revision counts before mutating either range, sort/validate nonoverlap, call NotePublication.remove_ranges once with those source bytes, remove ranges in reverse order, then set note source and perform current owned-link cleanup. Do not call a second remover with stale pre-marked-removal offsets or clear publication roots. A marked/ordinary mixed near-twin must prove both owners removed and retained trace roots shifted exactly once. No new public API or persistent transport is needed.

Proposed private implementation closure: factor the existing range publication/removal body of remove_selected_footnote_definitions into one actual-used `remove_selected_note_definitions(document, marked, ordinary, accept, publication) -> Result<(usize, bool)>` callable in comparison.rs, with the existing revision.rs632 caller using it. Its two concrete source inputs are both present in this feature. It validates each original Arc/source/owner span before any edit, computes disjoint ranges and physical note revision counts, and owns the one publication batch. No unused forwarding wrapper is retained. OrdinaryFootnoteOwner is not encoded as FootnoteCustody and never acquires B/N/P/D/O semantics. The concrete cross-file callable is:

```rust
pub(crate) fn remove_selected_note_definitions(
    document: &mut Document,
    marked: &[FootnoteCustody],
    ordinary: &[OrdinaryFootnoteOwner],
    accept: bool,
    publication: Option<&mut crate::revision::NotePublication>,
) -> Result<(usize, bool)>;
```

The return is the checked physical note-revision count and whether an ordinary owner was actually removed. The Boolean drives the single settlement call, never creation provenance or a public count. OrdinaryFootnoteOwner is pub(crate) only because revision.rs carries the returned vector to this actual consumer, with fields private to comparison.rs. No additional binding export is added. Discover the actual part/reference inventory once per resolution and reuse operation-local tree/range facts across candidate owners, without repeated whole-package copies. Account every added scan and allocation under the existing checked work policy. This is no reader-elision or performance-budget credit.

The actual normal native insertion has two revision wrappers, one body and one note. Complete accepted or rejected resolution must return2, not one owner and not an additional synthetic paragraph mark. M with one mark, one note-content wrapper and one body wrapper returns3. Duplicate numeric revision ids do not merge physical occurrences. Zero-reference N with one note wrapper returns1. Actual old/fixed public outcomes remain unexecuted, these are required assertions derived from physical source elements.

After all related stories render, validate removed ordinary ids have no remaining actual qualified references and retained graph is coherent. Preserve all-normal-note/reference pending work and comments before settlement. A failed later render/publication/reopen never commits the candidate. Keep existing zero-resolved return and sole final commit behavior.

## Concrete part-retention call and partial examples

There is one actual settle_footnote_custody caller, revision.rs745. Add `ordinary_owner_removed: bool` to that existing private function immediately before its publication argument. The resolver passes true only if at least one source-proven ordinary owner was physically removed in this action. In settle, keep pending scans, tombstones, selected marked owner checks, endpoint retirement and final custody validation unchanged. Add `!ordinary_owner_removed` only to the existing whole-part absent predicate at comparison.rs5960. False preserves marked-only behavior exactly. True retains the incoming part bundle despite unrelated orphan P01/P10 votes. No historical baseline bit is inferred or mutated.

Complete retaining-choice ordinary actions do not set this flag. Unsupported/partial ordinary actions also do not set it. They cannot acquire part-retirement authority merely by participating in a scan. Tests must distinguish an actual removal from a no-match candidate and prove unchanged marked-only provenance behavior.

For N's body ins id0 and note ins id1, Reject id0 then Reject id1 may rediscover a complete zero-reference owner and remove it. Reject id1 first removes ordinary note content but leaves its untracked paragraph shell. Subsequent Reject id0 cannot revive lost whole-owner proof and keeps current ordinary output. Both per-step results/counts and saved/reopened source are required, not an assertion that the two orders equal Reject All. Mixed-author/date/id partial cases use synthetic metadata without copying private authors. Current partial final-mark errors remain exactly `cannot remove the final paragraph mark` or `paragraph mark removal requires an adjacent paragraph` where their real current paths reach them.

## Remaining evidence

Root approves the independently reviewed grammar and mixed publication/settlement mechanism as the sole contract. This approves no implementation or native deletion/original-contributor final evidence. N06/N07/N08/N09/N10/N13/N14/N16 remain mapped in full. Final installed/public/SDK/Word/F287 gates and all original45A/14G/Q28/Q29/Q-S961-02 obligations remain. Root may adopt reviewed choices without asking an absent user, but source-only choice is not native execution evidence.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Select actual revision elements | Native accept/reject all, by author, inclusive RFC3339 range and current i32 id at revision.rs:507-544 | Existing RevisionScope only, token never a selector | list, resolve, save, reopen, resolve again |
| Retire ordinary owner with whole proof | Shared staged resolver and proposed private comparison helpers | Physical owner/reference proof, no B/N provenance | prepared source, main and note renders, graph settlement, reopen |
| Preserve marked-unit policy | validate/remove/settle existing FootnoteCustody | Existing V1 and narrow legacy contracts including atomic partial refusal | mixed ordinary/marked actions and marker retirement |
| Python public state | document.rs:17311-17400 getter and counted_mutation routes | Native result count and errors, existing Word authority and held-story publication | held and fresh snapshot, installed wheel, save/reopen |
| CLI public state | commands.rs:1776 revision_list and :1819 resolve_revisions | Existing selector conflicts/defaults and output publication | JSON/list counts, saved destination, failure output untouched |
| Subsequent compare | Existing public comparison routes | Actual fully resolved graph is comparison input, no diagnostic substitution | resolved destination versus independently asserted destination, subsequent real comparison and resolution |

No binding signature, selector default or error translation changes. Public behavior changes for newly proven ordinary whole-owner removal, so three-host SemVer assessment is required even without a signature change. Native `revisions` and all-story `story_revisions` remain their existing distinct APIs. Python revisions continue to use actual `story_revisions`, including per-element author/date/id/kind/story/text. A proof is not a public synthetic revision or an owner-count replacement for the actual element count.

## Behavior contracts and evidence

| Surface | Exact boundary | Primary source | Evidence state |
|---|---|---|---|
| Normal domain | omitted and explicit normal at signed ids, unknown/empty/special unchanged | comparison.rs FootnotePart and normal_note_owner:7368 | Static source fact, no execution |
| Marked provenance | Mandatory actual B/N token, positive owner binding, no orphan inference | comparison.rs:5157 and F-X287 | Preserved contract |
| Ordinary whole owner | Closed M/N grammar above, one direction, complete current owner/reference selection, zero or one reference | Q143 and N06/N07/N09 | Approved bounded policy after independent contract review |
| Real Word no paragraph-mark revision | Root Native1 finite insertion facts qualified, original contributor case and library outputs remain separate | N08/N16 and native packet/erratum/report bindings | Native insertion premise observed, general policy/deletion/original and final product qualification pending |
| Part presence | No baseline inference or unrelated legacy vote | N10, Q29 and current marked settlement:5901 | Approved ordinary-flow protection after independent contract review |
| Immediate failure | No partial publication or erased earlier success, original error ordering | revision.rs staged transaction and Python counted_mutation | Required local fault/refusal controls |
| Cost | Actual extra source scans and graph checks counted, no cheapness claim | Donor body measured extra parses and bytes, not current measurements | Final source-bound timing and deterministic work controls pending |

## Dependency readiness

The backlog has no formal provider dependency. Existing F-X272a/F-X287 semantics are preservation inputs, not newly claimed completion. PR452 is not a provider and its donor stack is not a dependency graph. Do not claim F391 until this revision's closed M/N grammar, shared original-coordinate removal batch and settlement decisions receive independent contract review and Root approval. The new Root native insertion is a qualified design premise only. Native deletion and N08/N16 contributor-original qualification remain explicit final debt, with original-input unavailability retained. Then serialize writers for comparison.rs, revision.rs, shared Rust/Python/CLI carriers and HLD03/04/10/12. Root's active compiler lane is separate and this author phase performs no compiler work.

## Acceptance criteria

| ID | Input or setup | Required observation or refusal | Consumers | Local discriminator | Final gate |
|---|---|---|---|---|---|
| A1 | N06 ordinary wholly tracked definition, no library markers, one matching selected reference | Removing choice removes only proven owner, retaining choice retains it, actual revision count exact | Native/Python/CLI | ordinary_note_whole_owner_resolution | Installed and native destinations |
| A2 | N07 paragraph-mark donor shape, zero/one/two references and existing unused owner | Zero/one qualify only by complete owner proof, shared/retained untracked owner keeps existing ordinary result or refusal | Shared resolver | ordinary_note_reference_closure | Graph/SDK |
| A3 | N08 contributor-original no-mark owner plus distinct Root Native1 actual inserted shape | New grammar must resolve the qualified Root shape with raw two-wrapper public count2 and exact A/R owner/reference destinations. Original contributor input is still independently required, never replaced | Native and installed consumers | ordinary_note_native_no_mark_shape and unsafe near twins, no current RED claimed | Root Native1 package/actions already fact-qualified only. Original contributor input, deletion oracle, repaired library/Word and no-repair reopen remain pending |
| A4 | N09 mixed author/date/id partial closures, A then B and B then A, accept and reject | Exact old ordinary per-step success/refusal and immediate-input atomicity, no fake unit grouping | All selectors | ordinary_note_partial_selection_preserved | Actual installed public counts and reopen |
| A5 | N10 stale orphan P01/P10 plus newly retired ordinary owner and separator-only part | Retain actual part bundle, settings/specials and opaque content, no stale vote | Shared settlement | ordinary_note_no_created_part_authority | Native graph/SDK and saved package audit |
| A6 | N13 unrelated unbound/hyperlink note/reference work, selected and unselected marked units | Current full pending lifetime and endpoint-only cleanup preserved | Shared resolver/compare | ordinary_note_mixed_custody_lifetime | All F-X28745A/14G and native debt retained |
| A7 | N14 actual per-element revisions, duplicate revision ids, dates at inclusive boundaries and no matches | Native/Python/CLI agree under their existing list projection, counts are actual selected elements, exact existing errors | Public routes | ordinary_note_public_revision_observations | Installed39/312/CLI/typing union |
| A8 | N16 original Word16.115, RC3 Word16.114.1 and two new-output families | Distinct original identities/actions/outcomes, no native aggregate or diagnostic pass substitution | Native/Word/public | Package provenance assertions | Actual Word/SDK final package receipts, original failures retained |
| A9 | Special/unknown/empty owner, aliased namespaces, raw gaps, retained shared target, settings and endnote companion | Exact retained bytes and ownership, existing refusal precedence, no broad graph deletion | Shared package/consumer | ordinary_note_preservation_and_graph | Graph/SDK/differential |
| A10 | Failure after earlier successful resolution, bad later story or publication trace | Immediate input remains exact, prior success remains committed, CLI output not overwritten | Native/Python/CLI | ordinary_note_failure_atomicity | Actual installed held/fresh observation |
| A11 | Fully resolved add/remove result saved/reopened and used in real subsequent comparison | Exact independent expected owner/reference destinations and subsequent compare/resolve behavior | Native/Python/CLI | ordinary_note_second_compare | Native qualified output and public installed results |
| A12 | Existing marked-only positive and invalid controls | Existing V1 placement, all original45A/14G, Q28/Q29/Q-S961-02 and F287 native debt unchanged | All original consumers | Existing affected cohorts plus mixed near-twins | Original RC3/new-family qualification, Issue430 remains open |

Intake crosswalk: N06=A1/A2, N07=A2/A5/A9, N08=A3, N09=A4/A10, N10=A5/A12, N13=A6/A12, N14=A7/A10/A11, N16=A3/A8/A12. The matrix rows remain authoritative in full, including excluded donor criteria. No donor test count replaces them.

## Test matrix

| Case | Combined state | Expected difference | Wrong implementation rejected |
|---|---|---|---|
| T1 | Raw ordinary inserted/deleted owner, all selected, both choices | Only removing choice retires owner | Remove every pending normal owner |
| T2 | Zero/one/shared reference, signed ids, omitted/normal/unknown type | Complete owned graph determines admission, not numeric positivity | Guess from empty owner or id |
| T3 | Exact real Word no-mark shape and nearest untracked-content twin | Authenticated grammar accepts real whole owner, does not erase baseline payload | Paragraph-mark-only fix or blanket footnoteRef shortcut |
| T4 | Partial note-only/reference-only selection, mixed metadata, both orders, save/reopen after first action | Current ordinary behavior at each immediate input, no reconstructed history | Make partial into atomic unit or cache prior proof |
| T5 | Ordinary retirement plus stale orphan vote, V1 marked owner and retained opaque/special graph | Mixed part retained without invented baseline, marked-only unchanged | Global stale P vote or blanket part deletion |
| T6 | Nested body/cell/control/header/footer reference sites, aliased namespaces and unsupported opaque scope | Physical admitted closure and original scope refusals | Body-only scan or model ordinal |
| T7 | Shared image/link target, unknown note relation, root gap and settings reference | Only actual abandoned owned relationships removed, retained bytes exact | Delete all note targets or clean serializer rewrite |
| T8 | Remaining unrelated note/reference revision plus endpoint relocation/completion | Full current pending scanner and endpoint-only retirement | Narrow donor scanner or broad bookmark deletion |
| T9 | Duplicate id/date boundary/no-match, malformed later story and held Python handles | Counts/errors/first-cause and atomic publication exact | Count owners or lose earlier committed state |
| T10 | Fully resolved saved/reopened destination and independently asserted expected package | Real second comparison and resolution, exact physical graph | Empty diagnostic report treated as semantic comparison |

Use bounded cases in existing carriers. Both directions/choices and the native no-mark discriminator are mandatory. Endnote topology, producer moves and newly constructed comparison custody belong to other stories, their existing behavior stays protected. No generic Cartesian native campaign or new test binary is proposed.

## Rejected alternatives

- Donor optional-token FootnoteCustody, because markerless ordinary ownership supplies no P/D/O authority.
- Drop final-paragraph safety globally, because retained owners still require it.
- Use an orphan B, author/time, adjacency, emptiness or missing reference as proof of a removed baseline owner or part.
- Let stale P01 vote after unrelated ordinary owner removal.
- Demand paragraph-mark tracking while claiming N08 accepted, because the required real Word case explicitly lacks it.
- Invent a permissive no-mark grammar without actual package qualification.
- Add persistent custom metadata or an operation-history cache to repair partial selection retroactively.
- Adopt donor whole-suite counts, diagnostics or old RC3 artifacts as current native/public qualification.

## Test plan

The backlog test gate is **regression**. Local work starts only after approval and a unique worktree/source claim. Use existing regression/integration carriers with the named unique tests above. Obtain old-source RED for A1 and the authenticated A3 source shape, retaining exact build/test name/artifact and raw error or output. Compare fixed-source GREEN for the same fixture/assertion bytes. If old source does not fail as claimed, return to design rather than manufacture a test expectation.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Before approval | Source/native premise | Reviewed M/N grammar and exact Root Native1 fact/erratum binding | Finite actual insertion premise versus proposed deletion/grammar policy, no general native inference. Original contributor native identity remains final debt |
| Local scoped | Regression | A1-A12 named existing-carrier tests | Exact counts, selected element identities, raw retained bytes, graph closure, all refusal/atomicity controls |
| Local scoped | Mutants | Drop reference cardinality/direction/selection, rebind orphan, borrow P vote, bypass final guard, body-only scan, erase opaque payload, count owners, suppress trace, skip subsequent comparison | Each compiles on identified fixed source and named discriminator fails, no unexecuted mutant credit |
| Local scoped | Review | Independent microscope repeated to zero defects, smells and nitpicks | Whole resulting source and tests, not author self-review |
| Local scoped | Verification | /verify --scoped F-X391, required HLD edits and prepared handoff | Scope checks and actual source-bound artifacts, no whole-suite worker reruns |
| Final sprint | Native oracle | Actual Word16.115 input/actions plus F287 RC3/new-family/native/SDK obligations | Exact package/action/version identities and no repair, both choices/orders where required |
| Final sprint | Public consumers | NativeAll/PythonAll and installed Python/CLI/typing union | Actual selected source, public observations, no import-only substitute |
| Final sprint | Composition/performance | Original F286 RSS/timing quiet window and existing deterministic source-work/Field budget controls | Identified successful artifact, full required scans preserved, no quota waiver |
| Final sprint | Integrated gates | /verify --full, immutable49 hashes, seven samples, three-host SemVer union, Word session, hosted CI final gate, F321 version bump, sprint review and close | Existing sprint debts remain pending until their real final evidence |

Use Rust1.97.1 toolchain first in PATH with RUST_MIN_STACK=8388608 and Cargo --locked --offline --jobs2. Long tests run background with logs and one controller owning each actual child/wait. This contract grants no execution before the normal claim. The S96.1 approved-story implementation ruling supersedes the unrelated-draft barrier, with exclusive source ownership and one compiler lane still required. Existing Target isolation, resource finalization and final artifact/adoption protocols apply. No cargo clean, hash recording, source application or toolchain upgrade is proposed.

## HLD impact

- `docs/hld/03-architecture.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/14-development-backlog.md`

Update all five before the local scoped source freeze and before prepare/integration. Describe current approved intent and chosen ordinary/marked boundary, not a donor adoption history. Implementation must update those HLD files before scoped verification and handoff. Approval records no product HLD implementation.

## Risk routing

- Any parser or serialiser: preserve unmodelled raw subtrees, exact inherited namespaces, qualified grammar, relationship graph and schema sequence. Applicable packaging and model rules remain in force.
- Public API of a published crate: no new signatures, but changed resolution semantics require three-host SemVer union and final publication dry-run/size checks.
- Shared semantic behavior with multiple consumers: actual same-input Native/Python/CLI selection, count, error, save/reopen, held-state and second-comparison evidence.
- Grammar, scope, compatibility mode or empty collection: zero/one/shared references, signed normal ids, specials/unknown/empty, ordinary/legacy/V1 and no-reference controls.
- Cached read facts or projections: operation-local source proof only, invalidated after each publication and reconstructed after reopen, held/fresh consumers agree.
- XML creation or relocation in multiple parent contexts: no new creation is planned, existing endpoint relocation under mixed settlement keeps its original parent/order/native obligations.
- Contributed PR or new issue acceptance: exact verified PR452 head3513f67c2d135065e19b61767ee2412c5d3e464e, full N-row mapping, excluded real native case preserved.
- External oracle comparison: exact Word version/action/input/output and original RC3 qualification remain separate from reduced fixtures and SDK validity.
- Performance budget or bounded-edit optimization: no optimization claim, count required source scans, preserve existing Field/work limits and final source-bound timing/RSS riders.
- WASM or PyO3 bindings: actual installed public evidence and existing final WASM checks remain required if affected by shared behavior. No unrequested binding surface.
- Completion status, capability ownership or evidence adoption: only Root's normal lifecycle can update status and must run actual policy checks after metadata changes.

These add to the integrated verify union. Font, no-default-features, rustdoc, crate artifact, WASM and other existing sprint riders are not removed merely because this story does not directly alter their provider.

## Hash harness

Expected unchanged. The49 recorded entries are immutable under the standing ruling. Any unexpected output delta blocks progress and requires its own actual finding, never a baseline rerecord. Seven source-bound samples and all original sprint qualification remain mandatory.

## Implementation checklist

- [x] Independently review and approve the closed M/N grammar and shared physical-coordinate removal contract.
- [x] Implement ordinary source-bound proof and real staged retirement while preserving independent marked-owner exclusion.
- [x] Qualify local OLD six-regression RED and reduced native-shaped insertion/deletion, partial, graph, owner, physical-count and actual second-comparison controls.
- [x] Preserve actual immediate refusal bytes and prior committed success in the genuine later-header error control.
- [x] Qualify ten named product policy sensitivities and separate M11 consumer/harness sensitivity. Preserve the original M03 survivor and actual discriminator refinement.
- [x] Update all five approved HLD files and reconcile current implementation intent before local verification.
- [x] Complete independent working microscope passes through pass4 and scoped format/strict lint, preserving failed epochs and lint-only applicability.
- [x] Preserve named original/native/installed/full/final obligations without claiming their acceptance.
- [x] Root integrates the reviewed source and performs the integrated metadata/status checkpoint.
- [ ] Final acceptance qualifies original contributor and native deletion, repaired Word/SDK, installed Python/CLI, original F287 controls and final hash/resource/compatibility/CI union.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and provenance |
|---|---|---|---|
| Q-S961-INT-143 | F-X391 A1-A12, especially A3/A5 | Recommend the concrete M/N grammar, separate ephemeral ordinary proof, unchanged partial behavior, shared original-coordinate removal publication and actual-ordinary-removal-only part retention. Root Native1 insertion is a qualified finite premise. Original contributor and native deletion remain separate final evidence. | ANSWERED by Root under the standing recommendation ruling after full independent pass1 fc69921a and exact Q226 correction review. The bounded M/N grammar, shared removal batch and actual-removal-only retention are approved. Original-contributor, native deletion and all final evidence stay pending. No new Q allocated. |
| Q-S961-INT-1252 | F-X391 preservation controls | Require the exact sixteen unsafe near-twin cases to retain their independently observed Ok2 result. Preserve refusal diagnostics and atomicity capture, but classify any refusal as failure. Leave genuine later-header refusal and product code unchanged. | ADOPTED by INT under the standing ruling after cumulative working microscope pass1 d33a28c5. This corrects the test oracle. Current recorded product outcomes remain successful. Corrected GOOD runtime and independent clean review qualify this local oracle correction. Named final acceptance remains pending. |
| Q-S961-INT-1254 | F-X391 T4 physical selection | Add a genuine multi-revision note selector control that selects reference100 and content102 while leaving mark101 pending. Require the actual owner, pending revision, physical count and payload to follow the immediate partial input. Requalify the same all-to-any fault and restored GOOD. | ADOPTED by INT after independent fault57 review0d2acf59. The singleton selector suite let M03 survive. This is a test discriminator gap, with no current product defect inferred. Keep nine qualified product detections and separate M11 harness sensitivity. |
| Q-S961-INT-1255 | F-X391 test source | Correct the assignment spacing diagnosed by strict lint. | ADOPTED after actual scoped static1 failure, no semantic behavior change. |
| Q-S961-INT-1256 | F-X391 revision occurrence type | Name the existing concrete occurrence-vector type in the existing module, preserving its actual contents and consumers. | ADOPTED after actual scoped static1 type-complexity diagnostic, no public API or new module. |
| Q-S961-INT-1257 | F-X391 marker grammar | Collapse the nested marker conditional while preserving short-circuit evaluation and the actual marker replace call. | ADOPTED after actual scoped static1 diagnostic, no parser policy change. |

No unresolved question is treated as approved by the user's standing recommendation rule. Root may adopt a concrete recommendation without asking the absent user, but cannot replace missing source/native facts with assumed evidence. Q28, Q29 and Q-S961-02 remain independently answered with their existing narrow scope. Q28's native positive remains unobserved, not passed.

## Historical first implementation checkpoint

Claimed Base970c4d4e6de524191af0191af0ee66369a282961 contains integrated F385 source/analysis policies. Independent OLD-native2 report93e42dde and Root canonical91744d3c adopt six genuine removing-choice regressions with all28 premises complete, six retaining choices and sixteen unsafe controls GREEN. Source1/Q1242 oracle and actual first compile/Q1243 diagnostic failures remain preserved, not relabeled.

The existing comparison/revision implementation now contains the closed M/N grammar, owner-local namespaces/attributes/scalars/gaps, same-direction actual reference ancestry, complete qualified reference census, independent marked-owner exclusion, whole current selector coverage, shared disjoint original-coordinate removal and actual physical counts. Discovery Result consumption follows the unchanged main render. Actual ordinary removal alone gates incoming bundle retention. Post-related-render qualified references are checked before settlement and the existing sole staged commit. No Native document.rs, lower Field, public API or F357 source change occurs.

The grammar and complete inventories have actual XML/attribute/namespace/range scans and allocations. Per-reference-part trees borrow actual package bytes and are reused across candidate owners. The note proof retains the existing immutable Arc and physical range, without another whole-story proof copy. None of this grants Source or work budget credit. All five HLD intent files are implemented before this source freeze, without claiming pending execution passed.

First fixed batch should share one fresh LIB and the two baseline tests, new partial-selector/order, mixed publication/graph and orphan-vote tests, plus the existing marked-only preservation control. Further full M/N admission/unsafe dimensions, all original F287 controls, new meaningful faults, independent microscope/scoped and binding/original/native/final acceptance still remain due. This checkpoint is not feature completion or an execution grant.

## Historical prepared LOCAL discriminator cohort

Root canonicald8868727 adopts the clean source4 component and actual fixed13 result. Twelve primary, sixteen unsafe, seven selector/order cases, the mixed publication/graph, P01/P10 and existing marked control are actually qualified. That is bounded implementation evidence, not a whole-feature microscope or completion. The reporting-escape diagnosis was withdrawn after actual AST/JSON examination. Original runtime reporting fields were already correct, and no functional reporting repair is claimed.

The next cohort changes tests only. Production comparison prefix and revision.rs remain byte-exact to source4. The mixed fixture adds a separate still-pending revision300 arm, so that one body is affected. The other previously qualified bodies remain applicable without duplicate replay.

| Acceptance | Prepared actual consumer or discriminator | Current state |
| --- | --- | --- |
| A1/A2/A3/A9 | Closed grammar28 private source axes, including multi-paragraph physical occurrences and unsafe attribute/property/gap/scalar/marker boundaries | Qualified grammar28 private axes in Native4. No public/native admission credit |
| A1/A2/A9 | Real zero-reference N, signed omitted id, explicit normal with aliases, opaque-header and unwrapped references, opposite outer direction | Qualified six cases in Native4 |
| A4/A7 | Every physical outer reference wrapper participates in author/date selection | Qualified three cases in Native4 |
| A6/A12 | Positively bound N-lost V1 owner is excluded independently of selection, while a legacy orphan cannot bind neighboring baseline payload | N-lost qualified in Native4 and corrected legacy qualified in Native5 |
| A5/A6/A9 | Unknown/empty note records, incoming settings/specials, endnote companion and real relationship targets remain exact | Qualified companion custody in Native4 |
| A10 | A committed first reference resolution survives an actual later header final-mark failure, with immediate-input byte equality | Qualified real later-header refusal in Native4 |
| A11 | Four independently constructed literal destinations enter actual same/changed comparisons and both independent resolutions, requiring real kinds/counts and empty repeats | Qualified four cases/eight second destinations in Native4 |
| A6/A12 | Mixed owner retirement retains unrelated revision300 and custody endpoints until the last real pending action completes | Qualified expanded mixed body in Native4 |

Meaningful named-fault preparation remains a separate source-bound campaign after this cohort qualifies. It must cover real cardinality, direction, complete selection, orphan binding, P votes, retained-owner final guard, all-story census, opaque gaps, physical counts, publication transport and actual subsequent comparison. No operator is credited from source prediction, setup error or mere101. Source4 and actual OLD/fixed epochs stay immutable.

Full working microscope, scoped fmt/strict and actual installed/CLI observations remain pending. Original contributor, native deletion and repaired Word/SDK qualification, original F287 controls and all final hash/resource/compatibility/CI gates remain separate debt. No new Source, parser, reader receipt, resource allowance or public API is introduced.

## Local preparation checkpoint

This is sprint-final-acceptance preparation, not delivery completion. The plan remains approved and the feature remains in-progress. Root owns integration and all shared ledgers/status. Base970c4d4e6de524191af0191af0ee66369a282961 remains the actual claim base.

Actual evidence is retained in the existing worker scratch packets. OLD native2 qualifies six genuine removal regressions with complete twelve primary/sixteen unsafe premises. First fixed Native3 has thirteen actual zero exits. Remaining Native4 has eight passing bodies and the separately preserved legacy setup failure, corrected and qualified by Native5. Unsafe16 now requires the actual baseline Ok2, with refusal diagnostics retained and always failed. Fault57 qualifies nine product detections and separate M11 harness sensitivity, while preserving actual M03 survival. Q1254 finite9 adds a genuine three-revision M case, qualifies GOOD8 cases, exposes M03 count3/owner loss versus GOOD count2/exact retained owner/pending101 and restores GOOD. Thus ten product sensitivities are qualified across distinct actual epochs, never relabeled as one fresh campaign.

Working passes1-4 and the incremental lint applicability apply to final source. Scoped static1 format passes and strict lint fails with three retained diagnostics. Lint-only Source9 preserves behavior, and actual scoped static2 format and strict changed-crate lint both pass. No functional replay occurs merely for syntax or plan-row reconciliation. Final cheap prose and generated-adapter checks apply to final metadata.

Hash harness remains deferred to the integrated final gate, expected unchanged. No49 entry is rerecorded. Original contributor/native deletion, repaired Word/SDK, installed Python/CLI and held/fresh projections, original F287 gates, complete workspace/installed tests, deterministic rendering/hash, seven source-bound samples/resource waits, SemVer/publication/WASM/no-default-features and CI/three-host final riders remain pending according to the governing plan. Reduced structural fixtures and local Native results do not supply those final authorities.

## Local integration checkpoint

Root integrated the exact reviewed worker source at e452d879 and consumed the preserved handoff at095db14f. The first integration retained the staged handoff after Git refused its removal. The normal followup consumes it without forced Git or history rewriting. All seventeen feature and review files matched the worker before consumption, with no semantic merge conflict.

After reviewed status was recorded, the prescribed policy suite passed256 tests with2 skipped in74.958seconds. The custody archive966c4228 preserves1270 authenticated members and the actual retained artifact. Root normally removed the clean worker and its exact dedicated temporary target, accounting for7205937152 bytes by the prior du inventory. The worker branch remains. Final native, installed, hash, resource, compatibility and hosted acceptance is still pending. The plan remains approved and delivery ledgers are unchanged.


## Proposed genuine LOCAL closed-owner provider checkpoint

NONAUTHORITATIVE proposal for Root adoption through the existing dependency-prefix checkpoint. This appendix does not change the closed M/N grammar, A1-A12, original test plan, five HLD files, source code or final acceptance. The plan remains approved. F391's ordinary closed-owner implementation can satisfy a formal downstream edge only after Root explicitly adopts this LOCAL conjunction, confirms source applicability/integrated ancestry and records the normal completed checkpoint with its required metadata policy checks. Reviewed status alone is insufficient.

The genuine LOCAL gate is the actually passed bounded implementation contract: admitted twelve ordinary owner/direction/resolution primary cases with physical3/2 counts and independently exact retained/removed payload/part/special/root/relationship behavior, all sixteen unsafe controls preserving their actual successful old result, complete physical selector and author/date ancestry controls including M100+102 selected/101 unselected, source-grammar private controls kept distinct from public admission, zero/signed/alias/reference-domain and marked/N-lost/legacy/opaque/unknown/companion controls, the mixed shared-coordinate/count/publication/lifetime cases, actual later-header error immediate-input atomicity, and four independent destinations with eight real second resolutions. Preserve all original first-error, no synthetic P/D/O, ordinary-removal-only part retention and marked-owner exclusion policies.

The gate also requires the ten actual meaningful product sensitivities across preserved fault57 and Q1254 epochs, separate M11 harness detection, exact restored GOOD, cumulative clean working microscope through pass4, final lint-only Source9 applicability and actual Source9 scoped fmt/strict passes, reviewed five-HLD integration and an integrated implementation ancestor of the downstream Base. Do not treat exit101 alone as detection. Keep M03's original singleton-input survivor and its later genuine multi-revision discriminator as separate actual outcomes. Preserve initial compile, fixture, lint and reporting-erratum history. No failed epoch becomes GREEN by this appendix.

Current applicability is bounded and explicit. Current revision.rs is exact to archived Source9. Comparison production and all F391 tests are exact, with only a later F402 formatting test changed. Direct staging/open/reopen/cache/commit and comment-reconciliation consumers are exact in the checked inventory. Field copy_fragment_part and attribute_source_span consumers are exact. Current styles_differ_from_part and the styles branch of flush_to_package_in incorporate the separately integrated F357 publication/compaction provider, not F391 behavior. Its genuine applicable provider qualifications are adopted in their own records. No whole-document/Field byte identity or fresh-current F391 artifact is claimed. No F378 fragment-import route is inserted into ordinary note resolution by this checkpoint. Any subsequent actual overlapping consumer change requires bounded reconciliation before downstream claim.

After approval and normal policy success, Root may record provider implementation completed in the existing run state and done CURRENT/BACKLOG cells, clearing owner, while keeping this plan approved. F406 still requires its separate actual F404 prefix and both integrated ancestors on its real claim Base. This checkpoint alone does not grant that claim or qualify the whole Word donor.

Original contributor PR452 and native deletion, repaired Word/SDK and original F287 acceptance, actual installed Python/CLI with held/fresh projections, complete workspace/installed suites, deterministic hash49/rendering, seven source-bound samples/resource waits, SemVer/publication/WASM/no-default-features and CI/three-host/full integrated review remain pending exactly as required above. No AS_BUILT or SPRINT_TRACKER delivery entry, final oracle claim, baseline change or release follows this LOCAL provider checkpoint.


## Root explicit LOCAL adoption and provider checkpoint

Root explicitly approves and adopts the complete preceding LOCAL conjunction using its actual source-bound evidence and bounded current applicability, including the disclosed F357 style-publication adoption. It is the genuine closed-owner implementation gate for F406, not an unperformed final oracle. All required local cases, meaningful sensitivities/restoration, independent microscope and scoped checks actually passed under their preserved epochs. The integrated source and handoff-consumption commits are actual current ancestors. Root records provider implementation completion and clears owner through the ordinary prefix route, with its required status policy and checkpoint. The plan remains approved and all named original contributor/native deletion, Word/SDK, installed and final riders remain due. No delivery ledger or full-donor success follows. F406 separately still needs F404 completion and real claim Base ancestry.
