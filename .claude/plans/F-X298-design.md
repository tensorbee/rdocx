# F-X298, Share Word models copy-on-write and splice the owner inventory

**Status**: approved
**Sprint**: S96.1
**Size**: XL
**Depends on**: F-X284, F-X295, F-X297

Root approved this whole design after the actual independent source-closure reviews and semantic reconciliation below. Delivery remains pending and unclaimed. No source lease or completion follows. The frozen proposal input is retained as nonauthoritative evidence under `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1`. Q-S961-03 keeps all26 stories in S96.1, Q04 keeps the original four TOC subjects and proof recovery, and Q05 requires F286 repair before close. No deferral or carry is selected.

F284's actual report is ranking/confidence evidence. Its old later-sprint scheduling recommendations are superseded by Q03, but its source refutations remain. Static loops and clone sites are not measured allocation counts, speedups or universal complexity proofs. Focused count/function diagnostics require a separate reviewed lease. Deciding timings and RSS run after composition, once under the original protocols. No product, native, compiler or oracle execution occurred during drafting.

## Problem

DocumentModel at document.rs:7945 owns CT_Document and opening_pair clones it. clone_for_staging25205 clones body and numerous owned related models/identifier collections while Parsed, styles and body-scan owners already share. WordPieces has Arc block/part records at binding5550, but assemble/inventory still walks current owners and prepare_word_revision11252 uses linear selected-owner search11316. Existing current sharing is not three fresh AST copies on every call, and COW isolation is not free proof of error or private identity equivalence.

## Spec reference

HLD03 Owned publication and causal paths, Shared Word document operations. HLD10 Python Word document operations and physical handle lifetime. HLD04 Checked Word operation source ownership. HLD12 Styles and cell edit performance contract. Operative F286 full contract and mandatory-authority extraction investigation.

## Approach

Before claim, split this XL parent into two concrete child contracts for Root registration, without dropping any parent scope. Proposed F-X298a (L) owns model sharing and all mutable gateways. Proposed F-X298b (L) owns inventory splice and selection. These names/sizes are proposals, not new registrations or approved dependency changes. Parent remains XL/pending until Root reconciles the split. Proposed child edges: a inherits F284/F295/F297, b depends on actual a plus those providers. Parent completion requires both and its memory gate.

Child a: preserve public CT_Document/CT_Body and model-accessor signatures unless the explicit API choice permits change. Private DocumentModel.value can become Arc<CT_Document>, retaining its existing substantive DerefMut gateway, clearing opening_clone before Arc::make_mut. This makes clone cheap but the first mutation can still copy the whole body. Private numbering, notes, comments/commentsExtended, glossary, settings/webSettings, theme/font table and identifier states can share only with an exhaustive field/mutation inventory. Use actual existing serialization/read proofs, never pointer identity as Source authority. Every mutable accessor, direct assignment, callback, typed edit, flush/readback/reopen and error restoration must invalidate or detach correctly. Private Field.source_owner_id and all30 mandatory identifier fields retain exact semantics.

The registered body-block goal means direct BodyContent owners, as named in HLD14. It cannot be promised by merely wrapping CT_Document in Arc. CT_Body.content is a public Vec<BodyContent>, so sharing each such block across current/opening/scans/pieces needs a real public representation choice or an existing-authority redesign. A private duplicate AST/vector is forbidden. Pointer fast equality is only for the SAME immutable stored allocation with unchanged ownership contract. Unsupported/private values retain actual old Eq and its transitive reads. This adds no unregistered paragraph-level COW promise inside a table/control or every related part. Actual detach costs there remain disclosed and all named related owners remain in scope. Child a approval is blocked until the direct-block representation and all mutable gateways close.

The retained source-only report `.claude/scratch/S96.1-design-inputs/f-x298/representation-contract-closure-1/REPORT.md`, SHA192d162893adf5ea6fdcd7145499fdbd85b111771aeeddc9b51c83002d339bbb, describes two concrete unselected migrations. Changing BodyContent's four Box payloads to Arc preserves CT_Body.content, body_children and slice/read signatures, while breaking enum construction, extracted payload and direct mutable access. Changing CT_Body.content to Vec<Arc<BodyContent>> preserves boxed enum constructors but breaks field literals, body_children's slice and its concrete slice consumers. Both require actual make_mut before returning mutable references. The user authorized the vector migration direction under Q07. Close the exact Vec<Arc<BodyContent>> surface and caller migration before plan approval. The enum-payload alternative remains unselected. Both provide potential immutable block owners, not F300's successful writer/owner receipt, projection survival or retained-root accounting. The existing private whole-document Arc remains a compatible preliminary factor with a deep first-write limitation. Version and concrete mutable gateway review remain required.

Child b: reuse existing WordPieces and WordOwnerIndexes. An actual prepared affected block interval and old/current context can re-inventory only that interval, retain exact qualifying prefix/suffix records, and update every mandatory later offset/parent/owner/index projection. Use existing indexed owner lookup instead of linear position only when its same_route/first-owner relation is proved. Keep actual full rebuild as debug oracle and release fallback. Form/signing/conservative modes retain their established complete paths unless separately proved. A local splice is not constant-time total: the mandatory final owner index can still visit every live owner. Count those visits, not only changed records.

F286 must be repaired before close. Its exact LocalCell302-byte and BindingPieces28-ID failures remain failed. Moving an optional custody certificate/model alignment root to mandatory storage is not omission. No surrogate generation/history, shadow model, identity normalization or recomputation of old eligibility from equal current model is selected. Any new ordinary authority must have real mandatory producers and preserve the exact Normal/Omit31-state, output, callback, scope and first-error contract before the final private overlay is rematerialized on the composed source.

## Consumer map

| Rule | Entry points/outputs | Provider | Lifecycle |
|---|---|---|---|
| Model clone/mutate | DocumentModel Deref/Mut, clone_for_staging, current Native model APIs | Actual current model plus existing opening/writer/source proofs | New/opened/clone/held, first mutation, refuse, save/reopen |
| Related state | All related model getters/mutators/flush/readback and identifiers | Same real part/model authority, Arc::make_mut only at actual mutation | Same-byte part replacement, Field identity and failure replay |
| Inventory | WordPieces.assemble/inventory, prepare/commit_word_revision, indexes.find/install_inner | Exact context/old physical owner matching | Insert/remove/move/property/no-op/conservative and held/fresh |
| Memory | Existing F286 registry/private overlay | Unchanged omission closures and mandatory comparator | Loan/COW/drop, N/4N, final calibration/RSS |

## Behavior contracts and evidence

| Surface | Exact behavior | Source | Discriminator |
|---|---|---|---|
| Public model | Existing CT_Body Vec and mutable/ref return types cannot silently become Arc payloads | DocumentModel7945, CT_Body model | External literals/mutation compile control if API changes |
| COW | Mutating candidate does not alter original model/private IDs/source/layout, failed edit publishes nothing | clone25205, DerefMut7985 | Original held snapshot plus failed candidate callback |
| Splice | Same full physical addresses, earliest compatible old scopes and parent matches, conservative retirement | Binding11252/11316 | Duplicate equal blocks and nested controlled/direct owners |
| Memory | No optional payload retained under mandatory alias, no new AST/history | F286 report and plan | Existing exact failed modes, graph/drop/control companions |

## Dependency readiness

F284 completed, F295/F297 pending/draft. All formal edges remain as registered until Root approves a split. Actual provider completion is required before claim. F286 is a memory acceptance provider with unresolved failures, not a presumed COW savings receipt. F291/F294 comparison attribution/output remains separate.

## Acceptance criteria

| ID | Setup | Expected | Consumers | Local test | Final gate |
|---|---|---|---|---|---|
| A1 | Full model/part mutation roster | Cheap clone and exact isolated first writes, old read/error order | Native | word_cow_keeps_real_private_and_source_identity | Native/Python/reopen |
| A2 | No-op/refusal/partial callback | Same bytes/scopes/held results, atomic publish | Native/Python | cow_refusal_keeps_original_and_held | Installed affected cases |
| A3 | Changed interval with duplicate/controlled owners | Exact full-rebuild owners/index/projections and retirement | Python | owner_splice_matches_real_full_inventory | Public original loops |
| A4 | Small/large edits | Reduced actual clones/unchanged record visits, mandatory index work visible | Native/binding | F295 real-work sensitivity | Consolidated F285/F294 timing |
| A5 | All actual omission and lifetime subjects | Unchanged31/30 state, raw output/error/private identity, actual omission | Private final composition | F286 full equivalence | Calibration/history/RSS |
| A6 | Existing public API and format outputs | No undeclared break or hash delta | Rust/Python/CLI | Compile/source/typed coverage | Full package/typing/hash union |

## Test matrix

| Case | Modes | Expected | Rejects |
|---|---|---|---|
| C1 | Unique/shared/no-added-Weak plus live held clone | Correct COW and old held state | Arc identity as immutability or destruction proof |
| C2 | Same-byte new source, namespace/field mutation | Actual re-read/old private identity rules | Pointer shortcut for Source or Eq work |
| C3 | Equal duplicate blocks, control/cell/nested/related | Earliest physical owner/parent semantics | LCS/ordinal-only splice |
| C4 | Same serial Native replacement and binding old piece state | Exact mandatory scopes/fingerprint | Fresh model as old witness |
| C5 | N/4N, loan/root held then dropped | Declared graph and bounded current state | Hidden retaining shadow or history chain |

## Rejected alternatives

No public Vec-to-Arc change without approval, second AST/vector, structural equality as Source receipt, blanket pointer equality, fake partial publication, skipped final index, F286 endpoint rename or new mandatory history. No automatic story deferral or completion from only a child.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Existing styles COW/source/held tests extended to exact new owners | Real predecessor clone work then isolation/semantic GREEN |
| local scoped | regression | Existing full-inventory debug oracle plus splice sensitivity | Exact physical owners and all mandatory visits |
| final sprint | regression | Original installed edit/compare consumers | Same live and reopened outputs |
| final sprint | regression | F286 final composed private/ordinary comparison | All-mode equivalence before unchanged RSS protocol |

**Test gate**: regression plus F-X295 work budgets and F-X286 memory comparison.

## HLD impact

- docs/hld/03-architecture.md: exact current model and inventory ownership.
- docs/hld/04-opc-and-packaging.md: source/read/writer/private identity boundaries.
- docs/hld/10-bindings-spec.md: unchanged or explicitly chosen model/handle API and publication.
- docs/hld/12-testing-strategy.md: real COW/splice/omission and final memory controls.
- docs/hld/14-development-backlog.md: Root-only parent/child sizes, gates and dependency registration if the proposed split is adopted before claims.

All shared HLD sections require Root source leases. No F286 endpoint registry change is selected.

## Risk routing

Cached facts, compatibility/public API, shared semantics, parser/serializer, binding and performance rows add exhaustive actual mutator invalidation, alias/private identity, same-input physical owners/errors, held/fresh/reopen and source-sensitive work controls. Any approved API change earns strict native compatibility/typing/package riders. F286 final equivalence/calibration/history/RSS remains required, no new budget or cap.

## Hash harness

Expected unchanged. Retained/source/model/PDF/raster outputs must not move. Comparison output changes remain F291-owned, not hidden in COW or splice.

## Implementation checklist

- [ ] Root registers the two closed child contracts before claim, preserving parent scope/edges.
- [x] Resolve public per-leaf representation and all actual mutation gateways.
- [x] Prove private identity/source/error isolation before Arc reuse.
- [x] Close exact changed-range/earliest-owner/full-index splice.
- [x] Obtain meaningful old-work RED and same-consumer GREEN.
- [ ] Reconcile F286 without endpoint/comparator change.
- [ ] Update exact HLD and keep final memory/timing/full gates pending.

Checklist note, 2026-11-12, claude INT at batch integration: the child-contract registration item stays open because the user-authorized vector migration under Q-S961-07 replaced the proposed split, so no child IDs were registered. The F286 reconciliation item stays open until the F-X286 overlay rebuild on this settled source applies amendment 1. The HLD is updated and the final memory, timing and full gates stay pending.

## Open questions

| ID | Affected rows | Decision/recommendation | Status |
|---|---|---|---|
| Q-S961-07 | A1/A6 | Recommend no unapproved public field break. A private Arc<CT_Document> does not deliver per-block COW. Select explicit migration or close a compatible non-shadow per-block design | Approved by the user in the consolidated answer. Technical closure remains required. |
| FACT-A298-SPLIT | All | Proposed298a model L and298b inventory L, parent all-scope completion, concrete edges above | Resolved: one XL parent with ordered internal stages, no child registration or new dependency edge |
| FACT-A298-1 | A1/A5 | Current authority extraction does not close F286. Any new mandatory producer must be proved without retaining omitted certificate/model | F286 remains required and unrepaired. No new mandatory authority or omitted certificate is selected by this design |

## Draft closure and source custody

Backlog test gate, verbatim: regression plus F-X295 work budgets and F-X286 memory comparison.

Actual current source paths and SHA256 values are in `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1/SOURCE_PINS.json`. Revalidate at claim. The original11 contracts, F291 Equal-output and F294 comparison ownership, F285 numerical protocols and F286 all-mode memory/mandatory-authority obligations remain unchanged. No missing factual discriminator is a user mechanism preference. The selected later closure sections approve the finite design. Actual implementation readiness, proving controls and final acceptance remain required without dropping registered scope.

Q-S961-07 decision. Authorize migration of the public owned body vector to a shared per-item representation, subject to an exact Rust migration contract and preserved Word and Python behavior.

The new vector can contain two slots sharing one Arc, including two copies
of a content control with the same nested paragraph addresses. Physical
occurrence identity must survive that alias. The Native
`paragraph_story_locations` inventory currently keys by CT_P address and
keeps the first slot. `content_index_of_table` selects a table and then
returns the first pointer match. The vector migration must supply exact
slot and nested occurrence selectors to these paths and audit other pointer
consumers under the selected occurrence contract below. A duplicate-allocation control must compare
both slots, then mutate one and verify the other remains isolated. Check
Native locations and the binding projections that consume them. Preserve
first-error order, strict Source identity and actual readers. An early
clone used only to restore pointer uniqueness would hide the new alias
case and consume the sharing this story is intended to provide.

Include the scalar `paragraph_story_location` pointer selection at
`crates/rdocx/src/document.rs:40357` and the story batch address inventory
at `crates/rdocx/src/document.rs:23210`. Keep their actual scalar and batch
reader order. The existing paragraph iteration order supplies the basis
for ordinal selection, and the old pointer search supplies predecessor
controls for independently allocated equal values. The new alias control
must also cover a shared content-control block, since its nested paragraph
address is shared across both physical parent occurrences.


## Selected complete retained-owner and occurrence contracts

Root selects the finite source contracts already independently reviewed in
`f-x298/owned-body-vector-migration-2`, `f-x298/occurrence-context-closure-1`
and `f-x298/related-model-gateway-closure-1` under
`.claude/scratch/S96.1-design-inputs`. Their actual reviews are
`../reviews/F-X298-owned-body-vector-contract-pass-2.md`,
`../reviews/F-X298-occurrence-context-contract-pass-1.md` and
`../reviews/F-X298-related-model-gateway-contract-pass-1.md`.
Each reports zero defects and smells in its own stated scope. Earlier defects,
source rosters, failed metadata reads and custody limits remain retained.
This is canonical technical selection, not whole-design approval or runtime.
The full inventory-splice contract and F297 provider approval remain due.

### Public direct body vector and physical occurrence

Select the Q07 breaking Rust migration to `CT_Body.content:
Vec<Arc<BodyContent>>`, with all existing BodyContent variants and their boxed
payloads unchanged. Native body_children returns the borrowed Arc slice.
Owned removals keep their owned BodyContent output using unique unwrap or
actual payload clone fallback. HTML fragment-owned vectors remain owned at
that boundary and wrap explicitly when installed. No generic BodyContent
wrapper or public mutability fiction is introduced.

Every current mutable route uses make_mut only on the selected actual body
slot, after the same old validation and outer model mutable gateway. Owned
whole-slot replacement installs a new Arc rather than first detaching the old
payload to overwrite it. Preserve actual kind/source checks, opening-token
invalidation, layout invalidation and memo order. This is also required by
F297's selected owned-return cell fallback. Other slot payloads stay shared.
Deep nested rows/cells/paragraphs retain their current boxed/owned vectors.
Iterative discard uses actual Arc::into_inner ownership: shared roots remain
owned elsewhere, unique roots drain without recursive root destruction.

Two public slots may contain the same payload Arc. Allocation identity alone
cannot select a physical occurrence. Both existing hidden-public measurement
entrypoints, Engine::measure_content and measure_content_deterministic, take
the actual `&Arc<BodyContent>` SLOT reference. Forward that real slot reference
through current owners. Qualify the selected physical vector slot as well as
its payload, preserving font/media/grid/policy/Source ordering. A detached
Arc alias or equal-new allocation is not that slot. Existing invalidation on
read-shaped mutable model access remains observable.

Comparison and template address maps use actual `(input_role, root_slot,
address)` keys, with real frame index at nested boundaries. Roles are the
actual paired input positions, not inferred from output tags. Pass concrete
occurrence context through current private capture/getter/publisher paths.
Do not install active-context TLS or search for the last equal pointer.
Existing FieldSourceOccurrence's part/span/path/budget facts remain authority.
Template membership may coalesce only exact same current/frozen owner AND
identical per-item pair groups. Conflicts retain the old refusal and every
physical/source/Field/writer event remains real.

Successful-reader Text/raw maps retain per-body-index groups through existing
private writer arguments. Overlay the SAME shared capture allocation with the
existing TemplateParagraphCloneLease's private extension around its actual
selected child, restoring before marks, next owner and every Err. Do not merely
replace work.capture while normalized output still owns the previous Arc.
No held capture lock during writes, new public callback or alternate AST.

### Whole retained model and related parts

Select private DocumentModel.value as Arc<CT_Document>, keeping its separate
Option<Arc<()>> opening token unchanged. Deref borrows the actual payload.
DerefMut FIRST clears the opening token, THEN make_mut and returns the real
mutable payload. No no-op or read-first shortcut postpones that invalidation.
Unproved/opening_pair wrap actual existing supplied models at their existing
reader/constructor point. Same_opening_clone still tests the distinct token,
never model Arc equality. Into_inner returns owned CT_Document via unique unwrap
or real clone. Equality explicitly compares underlying payloads so Arc identity
cannot suppress transitive Field/private reads. No source proof follows from
sharing.

Retained fields become these exact private owners:

| Field | Selected type |
|---|---|
| numbering | Option<Arc<CT_Numbering>> |
| footnotes | Arc<CT_Footnotes> |
| comments | Option<Arc<CT_Comments>> |
| comments_extended | Option<Arc<CT_CommentsEx>> |
| glossary | Option<Arc<CT_GlossaryDocument>> |
| settings | Option<Arc<CT_Settings>> |
| web_settings | Option<Arc<CT_WebSettings>> |
| theme | Option<Arc<CT_OfficeStyleSheet>> |
| font_table | Option<Arc<FontTable>> |
| identifiers | Arc<DocumentIdentifiers> |

Styles already uses Arc and keeps its actual proof policy. There is NO retained
endnotes model field. Keep actual relationship-resolved package parsing and
call-local endnote ownership. No new per-note/comment/paragraph related-part
Arc vector, persistent history or cache is selected. First mutation can still
copy the whole actual related part.

The retained related-model report's complete semantic operation tables and
FIELD_AND_GATEWAY_OCCURRENCES/CALLABLE_NAVIGATION worklists govern every actual
constructor, reader, mutation, flush, restore and carry seam, including shipping
sibling modules. Lexical counts are navigation aids, not runtime or call-graph
proof. Wrap only successful real parsed/constructed values at old installation
points. Optional malformed theme/font-table models retain old .ok behavior,
while numbering/settings/comments retain their actual fallible policies.
Footnote Source/default branches remain distinct from comments and endnotes.

Short make_mut loans occur at every old mutable acquisition, after its old
preflight, including callbacks and directly mutated registry fields. Optional
removal does not eagerly create a default. Owned working copies still clone
actual payloads, including namespace-closing note/comment copies. Public owned
snapshots/return types stay owned and borrowed members borrow the actual owner.
Do not expose Arc or add a temporary shadow to satisfy a borrow checker.

Keep numbering canonicalization, emission and restoration on BOTH Ok and Err,
actual live body/definition/instance IDs, related style two-way atomicity and
Source/namespace/writer work. Preserve footnote additive-only flush refusal,
comment parent/reply IDs and old imported empty-part pruning policy. Glossary
stale names/ordinals and metadata/source remain authoritative. Settings/web
retain their actual distinct invalidation and removal order. Theme serialization
precedes old staged graph work. Font-table license/source/owned snapshot and
unmodeled-table refusal remain exact.

All31 DocumentIdentifiers fields remain the same struct and value semantics.
Only the outer retained owner shares. Thirty fields stay mandatory, and
scanned_parts keeps its existing separate optional policy. Local identifier
transactions detach their LOCAL Arc before reservations and publish only at
the old success point. Actual scan/reconcile and authored/retired/pending IDs
are not replaced by Arc equality. Reopen retains its actual reader order,
provenance reconciliation, owned-settings carry, live numbering restore and
signature flags. No normalization or new endpoint classification is inferred.

Clone_for_staging shares unchanged handles and still resets the same four
layout caches/engines. Full preparation, actual Source/Field callbacks, dirty
flush, signature and resource/first-error order remain. Held documents/results
retain old owners until their real last root drops. Source counts, work gates,
borrow compilation, complete semantic-before-work RED/GREEN, old/new owned
returns, held/fresh/error/reopen and final F286 graph/history/calibration/RSS
remain actual implementation obligations. No known F286 failure is repaired
by selecting this representation.


## Rust compatibility and release-version boundary

The selected migration is a deliberate Rust source break under the user's
answered compatibility choice. It must not be described as a compatible patch
or published under the currently tagged minor line. Local tag inventory
contains v0.17.0 and rpptx-v0.15.0. These local refs establish version identities,
not remote publication or final release approval.

The next compatible release boundary for this selected source break is at
least stable-family0.18.0 and, for the affected shared public neutral types,
incubating-family0.16.0 under the existing family release policy. Preserve the
current package-family membership and minimum Rust1.93. No MSRV increase is
justified by this representation. The later authorized release preparation
must reconcile every actual package/dependency/Python carrier and archive
against its exact reviewed selected family version. No package version, tag,
push or publication is changed by this design paragraph.

Native compatibility controls deliberately include both old source usages
which cease to compile at the documented boundary and updated concrete
construction/read/mutation/owned-return examples which must compile. Compile
failure of an old Vec literal is expected migration evidence, never functional
RED. Python argument/default/return types and visible Word/PPT output remain
unchanged and require their own runtime/typing tests. Existing WASM exports,
CLI operations and downstream native clients must compile in their actual
recipes after explicit migration, without a parallel compatibility AST.

The release holds, privacy qualifications and separate final approval at the
reviewed release SHA remain in force. This version policy neither completes
implementation nor supplies archive/SemVer/publication evidence.


## Approved owner inventory and whole-story closure

Root selects inventory successor2 under
`.claude/scratch/S96.1-design-inputs/f-x298/owner-inventory-splice-closure-2`,
REPORT SHA256
`ba7ea5fab7fdcac1a7426c4509cfbcd0e3778a645af8e0a1c9139ac9f57dcc7b`.
Actual affected independent review2
`../reviews/F-X298-owner-inventory-splice-contract-pass-2.md` reports zero
defects, smells and nits. Original source1's actual-owner promise defect and
its review remain preserved. The correction narrows allocation claims and
preserves actual old qualified custody, not semantic/error acceptance.

Retain the six actual shipping prepared-splice paths and their complete
physical before/after reader, Source/Field/offset/owner/index/reservation/scope
and fallback clocks. The retained31-call and27-index lexical rosters are the
implementation worklist, not executed coverage or a complete Rust call graph.
No generic operation framework, new module/file/trait, identity epoch or
alternate AST is introduced. Unsupported publication retains its actual old
full owner/inventory path and observable error order.

Genuinely newly constructed/inserted WordBlockPieces use the actual current
body-slot Arc from the selected vector representation after their old real
admission. Retained qualified prefix/suffix success branches continue to clone
the WHOLE existing piece. With an equal-value NEW current Arc, pointer identity
misses, then full old Eq and qualified_block/private/read guards execute.
Successful carry keeps that old piece and its old block allocation. Do not
rebind it, describe it as the current slot, copy Field facts or invent an Arc
around its owned Option<WordBlockOwners>. A second equal-new match does not
silently upgrade it to current-owner identity. Every genuine held old edge and
new current owner remains visible to memory/lifetime evidence.

The pointer-first shortcut applies only when actual same-owner identity AND
the exhaustive pure primitive paragraph/raw-byte envelope hold. Properties,
private/Field/control/source-sensitive and every unsupported value execute the
old complete payload equality and actual guards. A source-qualified old piece
is not an arbitrary pointer certificate. Count the predicate and all retained
whole owner/index visits as real work. No constant-time whole splice or zero
inventory cost is claimed.

Owner lookup across a collision bucket selects the MINIMUM matching current
physical index after the actual matching predicate, preserving old earliest
owner semantics. Bucket insertion order is not authority. Same allocation in
multiple slots retains distinct physical occurrences. The existing complete
index/carry/refusal comparisons and independent full-owner reference remain.

Select the successor's existing-carrier controls for genuinely new piece
sharing, same-owner pure fast hit, equal-new miss/full Eq/qualified-old carry,
repeat-without-rebind, colliding bucket earliest physical owner, old held plus
new current COW and unsupported Field/opaque/source cases. Compare complete
source/IDs/parts/held/fresh/error state BEFORE work or Arc claims. Newly created
pieces avoid their actual old payload clone. Retained prefix/suffix paths keep
their actual old whole-piece Arc clones. Equal-new fallback can still perform
full Eq and retain separate allocations. No old work is relabelled new RED.

This one registered XL parent uses ordered internal implementation stages for
the selected root/vector/related migration, occurrence-aware readers and owner
inventory. The earlier child proposals remain unregistered. No child claim,
tracker, extra completion or formal dependency edge is created. All original
acceptance rows and full functional/numerical/memory/public gates remain.

Root's semantic closure confirms exact public vector/measurement signatures,
concrete mutable/owned-output gateways, related and identifier state, aliased
physical occurrences, actual Source/Field callbacks, serialization/schema order,
imported/opaque preservation, destructor/loan behavior, inventory scope and
explicit Rust migration/version policy. HLD03/04/10/12 and all risk riders stay
as listed. No new user question or compatibility waiver is inferred.

F295 and F297 now have approved provider contracts. Their actual genuine LOCAL
completion and integrated ancestry remain required before this story starts.
F298 itself has no final completion credit from this design. Actual scoped
source-bound semantic/work RED/GREEN, actual compiler/list/artifact inputs,
independent implementation microscope and integrated final Native/Python/CLI/
WASM/typing/archive/schema/SDK/Word/hash and F286 all-mode mandatory/private/
error/history/loan/calibration/RSS obligations remain pending. The known302-byte
and28-ID failures and held All states remain, with repair-before-close required.

## INT engineering clarification, 2026-11-12, root Arc sequencing

Stage 1a implementation evidence (/private/tmp/s961-f298-impl-1 run 005)
showed that the private whole-document root Arc is not a compatible
preliminary factor while the body is still owned. A root detach on a shared
staging copy moves every body payload, so a cell pointer captured before the
existing mutable step no longer matches afterwards, and 19 existing cell route
and work controls failed. The root change was backed out. Claude INT selects
landing the root Arc in the same stage as the authorized shared per-item body
vector migration (Q-S961-07), so shared slot payloads keep their addresses
when the root is copied. The mutable step stays exactly where it is. Outcomes,
public behavior and every acceptance row are unchanged. Only stage order
changes.

## INT engineering clarification, 2026-11-12, inapplicable alias namespacing

Stage 2 source inspection (/private/tmp/s961-f298-impl-1 runs 086 to 115)
found two planned alias defences unreachable in shipping source. Every
comparison SourceSnapshots body is freshly parsed through story_document,
CT_Document::from_xml and comparison_input, and the successful-reader model is
a fresh operation source parse. A shared slot therefore cannot reach the
comparison maps in either role or the read model, and no genuine RED exists.
Claude INT records the (input_role, root_slot, address) comparison namespacing
and the successful-reader per-index overlay as not applicable to current
source rather than adding dead code. The aliased comparison control
fx298_alias_comparison_matches_independent_occurrences is retained as the
guard that would fail if a future change let a shared slot reach comparison.
Every acceptance row is unchanged.

## INT clarification 1, 2026-11-12

Recorded by the claude INT under the authorized /run-sprint workflow from implementation evidence and independent review. It changes no other clause.

**Fragment default walk.** Plan lines 184 to 189 require `make_mut` only on the selected actual body slot, with other slot payloads kept shared. The field and template fragment import keeps one narrow exception: the defaults walk over a document freshly opened from fragment bytes. After staging, each slot has a second owner because the opening model is retained, so the walk copies every slot. Run 263 measured this and `fx298_fragment_defaults_walk_copies_every_slot` pins it. The exception is accepted because the walk changes nearly every paragraph-bearing slot, Base already deep-copied the whole model at fragment open (`opening_pair`, confirmed in git), and releasing the opening model before the walk is not proven safe while `fragment_dependency_companions`, `source_owned_numbering_remap` and the template writer's `document_source` may consult it. Total copying is no larger than Base. Independent affected review pass 5 (`F-X298-stage2g-snapshot-pass-5.md`, S9) required this record. The comparison inspection copy is not an exception. Its writes are conditional, so it moves to the lazy walker under the existing rule.

**F-X286 overlay reading of line 32.** For the F-X286 private overlay, Q-S961-INT-03 and Q-S961-INT-05 and F-X286 amendment 1 (adopted at 960abae2) govern the callback and context clauses of the line 32 paragraph. The overlay's mandatory `published_context` holds a `BodyItemContext` value from real mandatory producers and no model, block, byte-custody proof or alignment root. Internal binding recomputation that runs no user code is disclosed work, not a callback. Output, scope, first-error and the 31-state contract stay exact.
