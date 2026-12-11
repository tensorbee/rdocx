# F-X298, Share Word models copy-on-write and splice the owner inventory

**Status**: completed
**Sprint**: S96.1
**Size**: XL
**Depends on**: F-X284, F-X295, F-X297

Root approved this whole design after the actual independent source-closure reviews and semantic reconciliation below. Implementation is integrated and its approved current LOCAL provider prefix is complete. Final delivery remains pending, with this plan approved and all named final riders retained. The frozen proposal input is retained as nonauthoritative evidence under `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1`. Q-S961-03 keeps all26 stories in S96.1, Q04 keeps the original four TOC subjects and proof recovery, and Q05 requires F286 repair before close. No deferral or carry is selected.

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


## Adopted finite LOCAL provider checkpoint, 2026-12-04

Root read the complete readiness and proposed appendix atd9a856/d4050e, authenticated all nine input pins and exact proposal at23be11, and fully read the actual different-agent contract report at05124b. That report records0 defects,0 smells,0 nitpicks, SHA256d356fbba59ae48602f46b4d1e471c9d2b30e1c0002f24fbda467b9caa31f87bb. Root adopts the following exact finite LOCAL clarification under the existing workflow prefix exception. The literal Native33 plus binding45 roster is conjunctive. Every original final obligation remains. Adoption supplies no current runtime, affected implementation review, status completion or consumer claim.

# Proposed sole-plan appendix: genuine LOCAL provider checkpoint

Proposal only, for independent assessment and Root adoption into the sole F-X298 design plan. It is not an approved appendix, second design plan, runtime instruction or completion receipt. The existing approved implementation scope and original full test gate remain unchanged.

## Exact meaning and finite frontier

The original final test gate remains regression plus F-X295 work budgets and F-X286 memory comparison. This clarification proposes a separate genuine LOCAL implementation checkpoint under WORKFLOW.md:38-49 and complete-feature.md:157-171, enabling existing formal consumers only after actual local qualification. It does not redefine F286 as optional, claim an unperformed oracle passed, make final delivery done or grant numerical improvement from static code.

The LOCAL frontier consists of the existing implemented local A1-A4 predicates and the local provider compilation/source portion of A6, evaluated through exactly Native33 and binding45 below, applicable scoped verification and clean independent implementation review. These 78 named cases are conjunctive, not alternatives. They are an existing finite local roster transcribed from the actual composed run413 and run412 outcomes, not a claim that every current binding libtest remains one of only45 tests. Run only the required finite roster when current execution is missing, not a whole growing package suite. The Native artifact cannot satisfy binding cases.

A1 requires actual selected clone/staging/root/related/body-slot behavior: held and original models, private identity and source proofs remain unchanged after successful candidate writes, existing mutable routes detach their actual selected slots/owners, unchanged slots stay shared and resulting output survives reopen. A same allocation is only an ownership observation under its genuine immutable premises. It never establishes Source, namespace, field provenance or equivalent output on its own. The named Native cases also retain comment/control/Field/template/comparison route and first-error controls.

A2 requires no-op and refusal preserving actual original bytes, held values, source/private identities and existing publication rules. Binding held/fresh/reopened and failed/non-tail/empty-cell/refused-commit cases remain mandatory. These tests do not become a universal partial-callback or all-producer proof. The approved exhaustive mutation/source closure and applicable independent review must still account for any changed relevant path outside their literal bodies.

A3 requires the real full-inventory debug comparison, physical aliased occurrences, exact owner/projection/context/source predicates, earliest compatible collision member, held-handle retirement and actual successful/refused commit. Pointer misses on equal fresh slots must preserve the correct old whole piece. Unsupported/private/Field holders must run their real equality and re-read branches rather than gain a pointer shortcut. Ordinary fallback paths remain available. Existing form, related, opened-rich, dormant/birth and factory-ingress controls in binding45 are part of this finite checkpoint.

A4 requires actual observable copy/alignment/guard/read/index work from the existing counters, together with semantic outputs first. It does not replace the F295 complete catalogue, original timing protocols or F286 measurements. Preserve exact current test assertions and the approved predecessor sensitivity. In particular the two-size binding test uses sizes8 and64, requires all current pieces to hold current slots, text work [2*N,2*N-2,3*(2*N-2),1], insert work [0,0,0,0], and increasing mandatory owner/index visits. The pointer-hit control requires [6,6,22,0], the equal fresh-allocation control requires [6,4,12,0], and the unsupported suffix control requires [2*blocks.len(),0,18,2]. These are actual local units/assertions, not latency/RSS budgets or constant-time-total claims. No cap may be loosened merely to pass current source.

Local A6 requires actual compilation of the provider implementations and test bodies used by these two rosters, actual selected package/features/profile/config/dependencies and applicable source/compatibility review. It retains the user-authorized Vec<Arc<BodyContent>> migration, declared Rust signature changes and version policy. Existing historical all-target/all-feature strict clippy and source review can be reused only to their actual applicable inputs. The README/HLD signature correction and its documentation-test debt remain tracked. This checkpoint does not claim all current CLI/layout/HTML/WASM/external-client/package/typing surfaces compiled merely because Native and binding tests compile. Every final A6 rider remains due.

Source seats at Root4e0: Native document.rs:105354 and :105415 carry real private/source isolation and refusal, binding document.rs:21595-21823 carries sharing/pointer-hit/miss/unsupported/held controls, :21916 carries the actual splice/full-inventory/alias/save-reopen discriminator and :22003-22049 carries the exact two-size work predicates. Preserve the actual source when reconciling these line seats after changes.

## Literal mandatory Native roster, 33 cases

These are full historical libtest selector strings, each current leaf declaration uniquely located in CURRENT-NATIVE-SELECTOR-SEATS.json in the parent readiness packet. A current real Rust catalogue is still needed before claiming execution.

1. `comments::tests::fx298_comment_anchor_walk_detaches_only_its_slot`
2. `comparison::tests::fx298_cleaning_copies_only_marked_paragraphs`
3. `comparison::tests::fx298_guard_inspection_copies_only_written_slots`
4. `content_control::fx298_control_count_mirror_matches_its_replacement_walk`
5. `content_control::fx298_control_replacement_keeps_the_first_error`
6. `document::tests::fx298_alias_comparison_matches_independent_occurrences`
7. `document::tests::fx298_alias_occurrence_edits_stay_isolated`
8. `document::tests::fx298_alias_paragraph_readers_select_physical_occurrence`
9. `document::tests::fx298_alias_table_and_cell_readers_select_physical_occurrence`
10. `document::tests::fx298_alias_template_render_matches_independent_occurrences`
11. `document::tests::fx298_alias_text_box_forms_list_and_set_by_occurrence`
12. `document::tests::fx298_bookmark_gate_reaches_unwritten_raw_records`
13. `document::tests::fx298_clone_for_staging_shares_root_and_related_payloads`
14. `document::tests::fx298_cloned_text_box_paragraph_lists_both_forms`
15. `document::tests::fx298_cow_refusal_keeps_original_and_held`
16. `document::tests::fx298_detached_root_keeps_unchanged_body_slots_shared`
17. `document::tests::fx298_drawing_visitor_skips_slots_without_drawings`
18. `document::tests::fx298_every_related_owner_detaches_alone`
19. `document::tests::fx298_layout_input_shares_unchanged_slots`
20. `document::tests::fx298_masked_copy_detaches_only_masked_slots`
21. `document::tests::fx298_noop_field_preparation_keeps_slots_and_owners_shared`
22. `document::tests::fx298_noop_save_keeps_body_slots_shared`
23. `document::tests::fx298_noop_text_replacement_keeps_body_slots_shared`
24. `document::tests::fx298_replacement_keeps_admission_error_order`
25. `document::tests::fx298_selected_mutable_routes_detach_only_their_slot`
26. `document::tests::fx298_whole_slot_replacement_installs_a_new_handle`
27. `document::tests::fx298_word_cow_keeps_real_private_and_source_identity`
28. `field::tests::fx298_fragment_defaults_walk_copies_every_slot`
29. `field::tests::fx298_legacy_count_mirrors_match_their_mutable_twins`
30. `field::tests::fx298_mirrored_legacy_walks_keep_the_first_error`
31. `template::fx298_template_main_writer_keeps_refusal_for_distinct_frozen_origins`
32. `template::fx298_template_main_writer_publishes_repeated_shared_slots`
33. `template::fx298_template_preparation_keeps_each_aliased_slot_path`

## Literal mandatory binding roster, 45 cases

1. `document::fx237_combined_registry_matches_legacy_success_and_refusal`
2. `document::fx237_indexed_routes_match_legacy_first_match`
3. `document::fx237_revision_route_work_is_linear`
4. `document::fx241_form_certificates_require_unique_routes_and_unchanged_source`
5. `document::fx268_case_equivalent_story_parts_use_the_full_inventory`
6. `document::fx268_changed_existing_context_uses_full_inventory_before_publication`
7. `document::fx268_cold_splice_plan_state_after_ensure_and_handle_capture`
8. `document::fx268_opened_batch_optional_grammar_retains_full_fallback`
9. `document::fx268_opened_rich_batch_preserves_owners_without_fragment_writers`
10. `document::fx268_picture_bridge_preserves_binding_publication_and_refusal`
11. `document::fx268_selector_binding_matches_legacy_current_and_fallback_contracts`
12. `document::fx283_cell_properties_do_not_compare_unrelated_body_pieces`
13. `document::fx283_complete_table_membership_compares_native_inventory_and_projected_cells`
14. `document::fx283_direct_image_publishers_and_serializers_leave_no_dormant_facts`
15. `document::fx283_dormant_activation_preserves_serial_and_all_factory_ingresses`
16. `document::fx283_empty_cell_birth_and_refused_commit_publish_atomically`
17. `document::fx283_first_properties_relocate_held_paragraphs_and_text_retires_descendants`
18. `document::fx283_open_and_positive_replace_do_not_allocate_live_authority`
19. `document::fx283_open_retains_missing_link_error_and_unbound_link_removal_activates`
20. `document::fx283_plain_piece_facts_match_full_owner_source`
21. `document::fx283_property_validation_matches_fallback_and_preserves_other_edges`
22. `document::fx283_unbound_link_retarget_then_first_activation_reads_current_source`
23. `document::fx289_related_owner_needs_unique_part_and_eligible_source`
24. `document::fx297_body_lookup_keys_cover_real_full_piece_and_projection_producers`
25. `document::fx297_body_lookup_keys_keep_direct_fact_context_and_publication_histories`
26. `document::fx297_body_lookup_keys_match_across_original_scenarios_and_piece_states`
27. `document::fx297_candidate_pieces_keep_real_carry_reset_and_scope_policy`
28. `document::fx297_owned_cell_decline_keeps_related_mismatch_and_first_refusal`
29. `document::fx297_owned_cell_decline_moves_actual_table_for_five_properties`
30. `document::fx298_cached_handles_edit_their_own_aliased_occurrence`
31. `document::fx298_equal_new_slot_misses_pointer_and_keeps_old_piece`
32. `document::fx298_new_pieces_share_current_slots`
33. `document::fx298_old_held_and_new_current_copy_on_write`
34. `document::fx298_owner_splice_matches_real_full_inventory`
35. `document::fx298_piece_sharing_reduces_real_work_at_two_sizes`
36. `document::fx298_same_owner_pure_alignment_skips_payload_equality`
37. `document::fx298_selected_owner_lookup_takes_earliest_bucket_member`
38. `document::fx298_unsupported_same_owner_values_run_full_equality`
39. `document::issue389_first_run_replacement_does_not_scan_unrelated_owners`
40. `document::issue389_local_edits_do_not_scale_with_unrelated_package`
41. `document::issue389_non_tail_preparation_refusal_preserves_native_and_inventory`
42. `document::issue398_read_handles_visit_only_the_selected_owner_after_open`
43. `document::issue398_route_hash_collisions_preserve_exact_first_match`
44. `tests::import_errors_map_to_the_generic_public_error_class`
45. `tests::layout_error_maps_to_the_exact_public_layout_error_class`

## Source applicability and evidence admission

Historical evidence remains historical: product ad16c56f5d65230b35349b521cb5b383c9c1811c, integration b6cb26d02d8d362bf5933640481e5801f8aa9268, Native run413 33/33, binding run412 45/45, stage swaps and M1-M7, and composition pass3 at 0 defects, 0 smells, 0 nitpicks. Their actual source/config/artifact inputs, Base failures and retirement custody must not be relabelled current. Preserve the original absent custody HANDOVERs rather than inventing historical authority.

For each current provider path and required case, Root must reconcile the integrated reviewed source, subsequent relevant changes and actual compiler inputs against the source being qualified. Changed whole-file hashes alone are neither an automatic rejection of all old observations nor sufficient proof of continued applicability. Existing current evidence can be adopted only when its actual source, feature, configuration, tools and selected test predicate cover the same obligation. A later unrelated passing case or different worker executable is not a substitute.

Missing current evidence must use a separately authorized, source-bound method. Identify the real Cargo artifact and package/profile/features from its authentic build record, preserve actual executable/copy identity and full stdout/stderr, and use the actual catalogue to find every required selector exactly once. Each required body must actually pass, without failed, ignored, missing, unexpectedly filtered or unexpectedly skipped cases. Batched execution may share one binary, but retain unambiguous per-case outcomes and whole raw outputs. Retain source/config/index/feature/environment guards before and after. No executable path, successful result or current eligibility is conferred by this proposal.

The canonical Native producer24817 reported by Root is a possible reuse route after authenticating current applicability. Its F393 three-body result supplies no F298 result. Root is separately investigating a compatible current binding artifact/build route. No binding build environment, selector availability, successful link, current45 outcomes or artifact compatibility is presumed here. If the actual current source has renamed/removed a required case, reconcile the exact discriminator and sole-plan roster through independent assessment before crediting a replacement. Never silently delete or omit it.

Historical RED/swap/mutant evidence remains sensitivity evidence for its reviewed behavior. Preserve it without wholesale replay. A meaningful changed relevant implementation or weakened assertion requires a focused current discriminator and affected independent review, not automatic reuse of a stale semantic proof. Applicable scoped verification must cover the chosen current local frontier and relevant changes, without rerunning the final workspace/oracle union merely for prefix status.

The historical zero microscope is for the reviewed composition. Obtain independent review of this clarification and a genuine affected implementation/source-applicability review for subsequent relevant provider changes. The latter must identify actual reviewed current source and evidence, reconcile mutation gateways, identity/source authority, semantic/error order, real-work assertions and actual consumer compatibility, and reach 0 defects, 0 smells and 0 nitpicks. If all relevant unchanged portions are demonstrably still covered, cite the old clean review and exact current unaffected inputs rather than impersonating a fresh whole-source review. Root alone determines that the required complete applicability closure is present.

## Preserved final debt and actual failures

A5 is wholly outside LOCAL completion credit. All original F286 all-mode mandatory/private/omission, callback/scope/first-error, 31/30-state, graph/history/loan/drop/calibration/RSS and memory requirements remain. The exact LocalCell302-byte and BindingPieces28-ID failures remain failed and repair-before-close remains mandatory. Rebuild the original private overlay on the final settled F298 composition under amendment1 and all operative rulings. This prefix does not install new mandatory authority or erase an optional payload by renaming it.

Keep the original installed changed Python tests and complete integrated installed suite, F285/F294 consolidated original timing protocols, F295 full numerical/work qualification, Native/Python/CLI/WASM/typing/archive/schema/SDK/Word/hash union and every original risk rider pending until actual qualifying evidence. The hash49 baselines remain unchanged and may not be re-recorded. No new sample, cap, oracle waiver, public API, optimization, storage bridge or graph policy is introduced.

Preserve historical nonzero Base outcomes exactly: Native2, regression7, integration8 and layout issue424. Run417 remains a disk-full compile failure, not a body result. Run418 later ran with the actual CLI precondition. Those records are not newly passing or automatically disposed by a LOCAL pass. Their individual fixing stories and final integrated checks remain required. An actual new relevant failure in the proposed local frontier must be fixed and independently re-reviewed, never attributed to historical Base by assertion.

## Completion and exact consumer frontier

This proposal itself changes no status. Only after independent contract assessment, explicit Root adoption into the sole approved plan, actual passage of this genuine finite LOCAL gate with applicable scoped evidence, applicable independent zero implementation review, and verified integration ancestry may Root record provider implementation completion through the existing workflow. Root must verify all existing formal F298 prerequisites at their actual approved provider checkpoints as well.

The existing integration b6cb26d02d8d362bf5933640481e5801f8aa9268 must be an actual ancestor of the dependent claim Base, and subsequent applicable provider fixes must also be integrated and ancestral. Root can then set existing F298 RunState completed and CURRENT_SPRINT/BACKLOG done for the provider-prefix exception, run the required policy suite, retain the plan approved and keep all final debt in existing canonical/progress records. Do not create another tracker, append final delivery ledgers or mark the plan finally complete here.

The concrete immediate frontier is F394's existing dependency on the current shared immutable model/physical-owner/inventory provider. A qualified prefix supplies only that selected implemented provider behavior. It does not approve unfinished F394 B1-B4 design or authorize its claim independently of its remaining closure and other dependencies. Other already registered formal F298 consumers may rely on the same actual provider checkpoint only after their own source/capability/dependency and claim-Base ancestry checks. It supplies no F387/F358 planned API, successful writer certificate, final retention proof, F286 acceptance or unperformed oracle gate. If a consumer actually needs an unperformed final-only capability, the prefix cannot supply that capability by status alone.


## Separate binding build candidate reported by Root

Root's source inspections f4ba77, 2c3aa1 and372a6c report current rdocx-py default features empty, extension-module explicitly optional, and workspace pyo3 0.29 with abi3-py39. Root also found actual historical run411 `cargo test --locked --offline --jobs 2 -p rdocx-py --lib --no-run`, followed by direct execution run412. This makes a current default binding-only build a concrete candidate for separately qualifying binding45. It does not establish current successful link or select feature/linker overrides. The future authorized method must authenticate the actual current CargoJSON, profile/features/environment/dependencies and executable and real catalogue. This author did not inspect a target, execute the build or grant its settings. Native24817 and any future binding artifact remain distinct producers with distinct evidence.


## Q-S961-INT-2352, finite binding gate expects the wrong Cargo feature label

Actual Root87961, personally waited1bdc2b, completed the default rdocx-py libtest BUILD with exit0 in84.938431542seconds. Its genuine CargoJSON artifact lists features [default], while the prepared method expected an empty list at .claude/scratch/F-X298-finite-LOCAL78-finalizer-preparation2-20261204/FINALIZATION1/FINALIZED-METHOD/RUN.py:172 and validates that incorrect expectation at199. The binding crate declares an empty default feature, which Cargo still names in its artifact record. The method stopped after one completed child, before any catalogue or body. This is a method error, not a product failure or semantic RED. Original output and failed method remain immutable.

INT adopts exact features [default] for this actual default binding artifact, with extension-module still absent. Root postauth18510/122434 authenticated the original method guard, all actual source/configuration/HLD/index/ENV/tool and224 artifact pins, and preserved the genuine binding executable plus its whole hash and Cargo record. Prepare a fresh four-child continuation that reuses this exact qualified binding artifact and the already qualified Native24817 artifact, then runs the two positive catalogues before both complete body groups. Preserve all78 selectors, zero ignored requirements, ordinary failure handling and every original assertion. No Cargo rebuild is needed. Require an independent affected method assessment before the narrow runtime grant. No LOCAL completion, provider status or final acceptance follows the successful BUILD alone.


## Q-S961-INT-2353, binding picture control disagrees with actual ordinary writer count

Actual Root42822, personally waited6273a8, completed both exact catalogues and all78 complete controls with33 Native PASS,44 binding PASS,1 binding FAIL and0 ignored. The failure is document::fx268_picture_bridge_preserves_binding_publication_and_refusal at crates/rdocx-py/src/document.rs:22938. The body target case passed. The cell target with text_edit=false reached ordinary.assembled_current_writer count18 against expected20, after exact legacy inventory/location, whole serialized bytes, reopened pictures, selected text and bold assertions passed. The text_edit=true iteration and later assertions remain unvisited. Root postauth86077/05e2d8 authenticated the complete original guard and all source/index/ENV/configuration/tools/HLD/224/current artifacts. No BUILD occurred in this continuation. Actual latest compiler remains87961.

INT adopts tracing actual ordinary writer invocations and counter updates against the current owner sharing path before editing either implementation or expectation. An independent read-only diagnosis is assigned. Preserve all semantics and complete third-case execution. If the exact expectation is stale because genuine calls disappeared, replace it only with an independently justified current causal count, keeping exact evidence of every real call and all mandatory work accounting. If billing is missing, repair the real producer accounting rather than weakening the control. Do not drop this required binding selector, use Native passes as a substitute, call the finite gate passed or rerun the complete78 solely for one repaired body. The full conjunctive LOCAL gate remains unpassed until a genuine applicable repair and affected GREEN evidence resolve this failure. All final riders remain pending.


## Q2353 finite current writer-route observation

Root prepared an unapplied narrow diagnostic at .claude/scratch/F-X298-Q2353-writer-route-diagnostic-proposal1-20261204, manifest44dd1edf9e70c909854580ab5c45148a1ee35a3d12a0d0957fc5067434b2eb4c. Two existing files only. The existing Native output notification keeps all real counter updates and can temporarily print actual Rust call paths for assembled writes and normalized copies under the explicitly selected diagnostic environment. The existing binding body retains every old semantic and exact count requirement, deferring only count assertions so all three independent actual cases can complete before the original failing count is reported. This does not justify any changed count or count as final performance evidence.

Apply only during Root's separately coordinated exclusive product source slot after an actual worker freeze, within the unchanged existing files. Preserve complete before/after/inverse and actual source/ENV/artifact ownership. No new API, type, module, source allowance, parser, replayed edit or external observation. The diagnostic uses only the selected fixture's own function calls. Its original count failure remains required until an actual causal mechanism is reconciled. Restore temporary instrumentation before the normal affected GREEN and independent implementation review. No diagnostic source, Cargo or runtime execution is claimed by preparation.


## Q2353 actual retained predicate observation

Root fully read independent causal pass2fe2157a6 atdd8950. Actual6353 reconciles all18 writer events and byte sums, with all three semantic case tails. The precise remaining condition is the actual retained_main_xml predicate and saved-side block-record disposition. Root adopts the finite unapplied proposal2d1b9236a to observe only already-produced branch/byte operands with the original one serialization and unchanged authored/model short circuits. No extra parser, writer, edit, permission or changed count is introduced. This temporary A2 phase runs in the free second product slot while F358 source is frozen. Restore all temporary code before normal GREEN. No lower count or LOCAL completion follows from diagnosis alone.


## Q2353 test-only current path reconciliation adopted

Root fully read independent causal pass3 SHA71fee36122dd4727eea2f3089d3fb31c0aaaaa86ead930fbc97df8520c04310a ata31067. Actual existing cell parsed models match and current serialization succeeds with exact retained byte equality in both debug saved sides. The document differs only in root namespace declaration order. This truthfully selects different unchanged retained-main preservation branches and explains the two absent cell debug source-block writes. Every actual producer count/byte sum is reconciled. Adopt the exact normal test-only fix:18 ordinary writers each case,5cell/7document normalized copies and1 each picture normalized/record copy. Keep every original semantic assertion and case before work checks. No production, counter, ceiling, Source or public API change. Historical20 remains valid for its own source. Temporary instrumentation is restored. Applied independent review and actual normal focused GREEN remain required, then reconcile reusable77 current passes without repeating unaffected bodies solely for paperwork. Full LOCAL/provider and final debt remain pending until actual qualification.


## Current approved LOCAL provider-prefix qualification, 2026-12-04

The genuine conjunctive finite LOCAL gate now passes Native33 AND binding45 with0 ignored. Root current qualification receipt b34cd05a77261115c02f3e3a64957b96c1a5847dc216efb44269956ddc4ddd0f binds actual77 unchanged-source current passes42822/6273a8 and actual normal corrected-body GREEN61993/4f024c, with independent current-source and applied review, source400/config/tools/ENV/HLD identity and original provider/prerequisite ancestry. No unaffected body was rerun solely for paperwork. Both temporary diagnostics are restored. Normal source differs only by the reviewed strict existing picture control, with all semantic assertions preserved.

Under the explicitly approved local provider-prefix exception, record implementation completion and clear the owner in the existing delivery rows/run state. This satisfies the formal F394 provider edge only at an actual Base containing original provider integrationb6cb26d0 and this scoped reconciliation. The plan remains approved. Preserve progress and all final regression/F295/F286/A5/memory/first-edit/RSS/timing/installed/302/28/hash49/Word/schema/API/package/three-host/full-union and release obligations. Do not append AS_BUILT or SPRINT_TRACKER, mark this plan completed, claim final acceptance or publish. Workflow policy tests run immediately after the status transition, with their actual outcome recorded separately.
