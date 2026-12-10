# F-X299, Share PowerPoint package metadata copy-on-write and bound structural commits

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284, F-X295

Canonical design approved by Root after the independent finite whole-contract review and semantic closure. Delivery remains pending and unclaimed. All user-authorized stories remain in S96.1. Implementation, actual F295 provider completion and final qualification are still required.

F284's actual report is ranking/confidence evidence. Its old later-sprint scheduling recommendations are superseded by Q03, but its source refutations remain. Static loops and clone sites are not measured allocation counts, speedups or universal complexity proofs. Focused count/function diagnostics require a separate reviewed lease. Deciding timings and RSS run after composition, once under the original protocols. No product, native, compiler or oracle execution occurred during drafting.

## Problem

Presentation derives Clone at rpptx/src/lib.rs:1196 with ordinary package, MediaStore and theme containers. Slide/layout/master records already share Arc, and media/package payload bytes already share. Python picture insertion reaches two Presentation-level clones (shape.rs:1898 then Native ShapesMut::add_picture23315), followed by separate package/media metadata work, not three deep deck/media-byte copies.

Structural commits8109/9920 stage/reopen and traverse metadata while reusing actual parsed records, field IDs and media hashes. Debug adds an independent ZIP oracle. Native replacement6243 uses staged_package(false), but only binding replace_all has the cited saves_as, not every replace_text. Current PPT elapsed attribution is unmeasured.

## Spec reference

HLD03 PowerPoint checked XML ownership. HLD04 Checked PowerPoint XML transactions and The package. HLD10 Live PowerPoint masters and layouts, The PyO3 lifetime problem. HLD12 PowerPoint checked XML qualification.

## Approach

Keep three ordered internal substages under this parent. A makes private
Presentation.package, Presentation.media_store and Parsed.package immutable Arc
owners, with short Arc::make_mut loans at every actual mutation gateway.
Successful field-ID vectors become Arc<Vec<String>> only after their real
scanner or exact source-qualified carry. Keep both existing Presentation-level
picture stages, their local package/media transactions, connector refresh,
validate_owned_part and delayed publication. No in-place shortcut is selected.
Current themes have no nonempty production producer, so retain that empty
representation rather than adding speculative sharing.

B retains existing changed-record, exact Parsed source/record/relationship and
complete reread authority. The only new graph omission is the actual parsed
relationship uniqueness leaf selected below. All other graph, writer, source,
Field, signature and error checks remain. Writer-sensitive replacement keeps
staged_package(false), including no-hit and cascading cases. No universal
incremental validator or new writer certificate is required or implied.

C amortizes only the real bulk-import numeric maximum through the existing
SlideImportContext. Independent naming/ID policies retain their current scans.
Existing captured generations, scopes, current physical addresses and explicit
survival maps remain the live-owner authority. Borrow the current layout and
master through the reviewed private signature at all four consumers.

The complete current operation domain is covered by these genuine new gains,
existing qualified mechanisms and exact old fallback. This does not supply a
performance result or waive any A1-A6 test or numerical gate. No public stable
owner API, cache, feature, module, generic or new resource limit is selected.

## Consumer map

| Rule | Entry points/outputs | Provider | Lifecycle |
|---|---|---|---|
| A clone/picture | Presentation clone, ShapesMut::add_picture, Python ShapeCollection.add_picture | Actual private package/media/theme owners and checked transaction | Original/candidate/held, decode or late refusal |
| B commit/replace | commit_owned_parts/commit_candidate/reopen, try_replace_text/all_expected, binding replace_all | Actual Parsed/package and changed-record authority | Source-preserving no-op, changed XML, signatures and reopen |
| C structure | add/remove/move/duplicate/import slides, live owner resolution | Current slide IDs/part identity plus actual scope authority | Before/after insertion/removal and old/fresh handles |
| C geometry | layout_and_master and public shape geometry | Genuine borrowed layout/master records | Retained unprojectable master Err, mutation/reopen |

## Behavior contracts and evidence

| Surface | Exact boundary | Source | Discriminator |
|---|---|---|---|
| COW | No candidate mutation leaks, no deep media-byte clone claim | Presentation1196, MediaStore2966 | Shared original and failed picture candidate |
| Commit | Same source/graph/media/field/signature checks in old order, real fallback | lib.rs8109/8144/9920, package reread | Unchanged unsupported XML plus changed edge, new/in-memory ZIP fallback |
| Replacement | Ordered pairs can cascade and mismatch refuses atomically | lib.rs6243 onward, binding1760 | Later pattern matches earlier output, no-hit invalid source |
| Addresses | Existing public IDs/indexing/stale behavior unchanged | Existing live PathSeg::Slide and prepare/publish owners | Insert before equal slide, reorder/remove, held/fresh |
| Master | Same private return information/error, no long-lived borrow across mutation | lib.rs9498 | Imported master Err and actual geometry |

## Dependency readiness

F284 completed. F295 has an approved design, and its real budget provider must complete before claim. F301 owns byte/resource sharing, F303 package-open moves, F305 parallel output, F306 PDF resource identity and F307 ZIP compression. This story does not absorb them or change their formal edges.

## Acceptance criteria

| ID | Setup | Expected | Consumers | Local test | Final gate |
|---|---|---|---|---|---|
| A1 | Shared deck and late invalid picture/edit | Same isolation/source/atomicity with fewer metadata copies | Native/Python | ppt_metadata_cow_keeps_failed_candidate_isolated | Installed picture/clone/reopen |
| A2 | Changed slide/notes plus unchanged/opaque parts | Same complete output, graph/field/private identity and first refusal | Native/Python | ppt_delta_commit_matches_checked_whole_path | Schema/SDK/corpus/hash |
| A3 | No-hit/cascading/count mismatch replacement | Same counts, run formatting, first error and publication | Native/Python | ppt_changed_records_keep_replace_contract | Ordinary public replacement |
| A4 | Sparse/high IDs and all structural publishers | Exact new IDs/part names/order/held scope behavior | Native/Python | ppt_structural_index_keeps_sequence_and_owners | Structural consumer union |
| A5 | Master lookup and unsupported imported master | Same geometry and error without whole master clone | Native/Python | master_geometry_borrows_current_record | Native/geometry controls |
| A6 | Small/large deck at fixed touched owner | Actual metadata/graph visits bounded as admitted, fallback visible | Native/Python | F295 real-site sensitivity | Consolidated ordinary timings |

## Test matrix

| Case | Modes | Expected | Rejects |
|---|---|---|---|
| C1 | Original/candidate/held and late decode/graph failure | Exact unchanged source/model/relationships | Premature make_mut/publication |
| C2 | Parsed versus in-memory, opaque unsupported source | Original reuse or checked ZIP/full fallback | Arc as graph/field authority |
| C3 | Duplicate-like slides, sparse IDs, raw XML replacement | Same allocated IDs and scope retirement | Ordinal cache or stale stable-ID substitute |
| C4 | Replace text versus replace_all cascade | Actual distinct consumers preserved | Blanket saves_as removal |
| C5 | Imported master Err | Original real error and geometry policy | Cloning away or fabricating a usable master |

## Rejected alternatives

No three-whole-deck-copy assertion, automatic incremental graph validation, skipped unchanged XML admission, stable slide ID as captured authority, guessed next ordinal, or output renumbering. Do not replace the existing debug independent whole-deck oracle with a new self-check.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Existing issue389/local edit, checked XML and live-owner carriers extended by named cases | Real semantic/refusal agreement then copy/visit RED/GREEN |
| local scoped | regression | Existing debug checked_commit reference | Old whole result/error and exact source bytes |
| final sprint | regression | Installed PPT structural/replacement/geometry plus schema/corpus | Same actual consumers |
| final sprint | regression | F295 ordinary catalogue | Original ratios on composed source |

**Test gate**: regression plus F-X295 work budgets.

## HLD impact

- docs/hld/03-architecture.md: package/media/theme COW and current graph ownership.
- docs/hld/04-opc-and-packaging.md: exact changed-entry proof and checked fallback.
- docs/hld/10-bindings-spec.md: stable public addresses/lifetimes and private geometry borrowing.
- docs/hld/12-testing-strategy.md: real metadata visits, source/error and live-owner controls.

## Risk routing

Cached facts, parser/serializer, compatibility/order, bindings and performance add all actual mutator invalidation, opaque/source/graph and first-error proof, same-input Native/Python, held/fresh/reopen and semantic-success-before-count assertions. Final SDK/native-corpus/hash/typing/WASM/package gates remain once at union.

## Hash harness

Expected unchanged for package, media, text, render and deterministic IDs. No dedup or renumbering delta belongs here.

## Implementation checklist

- [x] Freeze A/B/C actual caller and mutator roster and count sites. Old baseline8 six genuine work REDs plus two positive controls.
- [x] Close COW gateways and actual part/field/graph authority. Every named gateway detaches at its borrow, independently reviewed.
- [x] Prove complete delta-error ordering or retain full fallback. A1 late refusal, A3 no-hit invalid source and the signing first-error control.
- [x] Close ordinal/part sequence and live-owner mapping. A4 structural index and import maximum visits 5.
- [x] Obtain real work sensitivity, old-path equivalence and scoped review. Composed controls GREEN over integrated F-X296 and a clean three-pass microscope, recorded in `../reviews/F-X299-scoped-verification.md`.
- [x] Update exact HLD. HLD 03/04/10/12 updated within the listed set.
- [x] Adopt accurate feature-local metadata, pass affected cheap checks and validate the actual scoped final-acceptance handoff against source Head `931b84487715645ccc6ec3245d744cff37bed9ba`.
- [ ] Retain and qualify the final ordinary, native, package, binding, numerical and catalogue union. Local work bounds alone cannot complete this story.

## Open questions

| ID | Affected rows | Recommendation | Status |
|---|---|---|---|
| FACT-A299-1 | A2/A4 | Close exact incoming graph/field and allocator invalidation roster before delta/index selection. Current source does not prove it | Closed by the finite whole-contract disposition below: selected parsed uniqueness/import maximum plus complete current graph fallback |
| FACT-A299-2 | A1 | Prove public ShapesMut isolation while an already private binding candidate avoids only redundant staging | Resolved by retaining BOTH real picture stages and their later validation while sharing private metadata. Actual isolation/work controls remain due |

## Draft closure and source custody

Backlog test gate, verbatim: regression plus F-X295 work budgets.

Actual current source paths and SHA256 values are in `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1/SOURCE_PINS.json`. Revalidate at claim. The original11 contracts, F291 Equal-output and F294 comparison ownership, F285 numerical protocols and F286 all-mode memory/mandatory-authority obligations remain unchanged. No missing factual discriminator is a user mechanism preference. The selected later closure sections approve the finite design. Actual implementation readiness, proving controls and final acceptance remain required without dropping registered scope.


## Reviewed partial package and master input

Root adopts the bounded source facts in
`.claude/scratch/S96.1-design-inputs/f-x299/package-contract-closure-1/REPORT.md`,
SHA256 `be68c75d51d3237208371cd6f19692c526e296fadf99f104ae3937c775aabf5b`.
Independent review `.claude/reviews/F-X299-package-contract-pass-1.md`
reports0defects/0smells in that partial scope. This does not approve the whole
story or claim an implemented clone/work reduction.

The compatible private storage direction is Arc<OpcPackage>, Arc<MediaStore>
and immutable shared field-ID vectors in actual Presentation/Parsed owners.
Public OpcPackage/ContentTypes/Relationships shapes stay unchanged. Preserve
Parsed's exact stored-name/payload-allocation/relationship proofs and actual
changed-part field scanner. Shared storage never supplies missing Source or
Field authority. Every actual mutable/delegated write must detach its private
owner. The complete gateway roster remains technical closure work.

Owned staged_package/reopen/reread signatures still require real package
metadata cloning and an unmodified read baseline. First detaches and stage
costs remain visible. Current theme records have no populated production
producer, so a shared themes representation supplies no positive measured gain.
Public ShapesMut picture isolation and actual preflight/order remain unchanged.
The binding's private candidate cannot cross crates through an invented
private bridge. General B graph/readback and C allocator/address bounds remain
unclosed, with old complete behavior required on unproved paths.

The private geometry direction can return borrowed layout/master values from
`layout_and_master`, cloning the actual stored error text only on Err. Its four
current consumers use inherited-transform reads, and the staged layout setter
publishes only after those borrows end. This callable is source-closed as a
candidate, not implemented or semantically qualified. It does not complete C.
No edge, API, count, budget, status, final protocol or F286 obligation changes.


## Reviewed finite private-owner gateway contract

Root adopts the bounded private A ownership/gateway and master-loan contract
in `.claude/scratch/S96.1-design-inputs/f-x299/owner-gateway-closure-1`.
REPORT SHA256 is
`86877bbbd81812b35ef72ef94d314a60145ab22aad7de0d08b9eb9d2821c6caa`.
Actual independent review
`.claude/reviews/F-X299-owner-gateway-contract-pass-1.md` reports0defects
and0smells in that scope. The exact initial pins and final F295 append-only
applicability are preserved, not relabelled byte equality. No product ran.

The concrete private field types are Presentation.package Arc<OpcPackage>,
Presentation.media_store Arc<MediaStore>, Parsed.package Arc<OpcPackage> and
Parsed.field_ids HashMap<String, Arc<Vec<String>>>. Immutable reads keep shared
borrows. Every reached mutable field/local transaction uses a short make_mut
borrow, preserving earlier validation and actual argument/callee order.
Parsed.package is never mutable. Public OPC/content-type/relationship types
and signatures stay unchanged. No new public bridge is selected.

The finite gateway table in the authenticated report is the implementation
worklist. It includes property/theme/master/layout/comment/notes/import/slide/
picture/click/SmartArt/media/chart/font/header-footer writes in lib.rs and all
production child-module writers: embedded replace/invalidate/remove/XML-source
branches, html::prepare_links, pdf::append_link_overlay and odp::attach_notes.
Exporter reads and test-only invalid-map writers are separate. Existing test
mutations need mechanical adaptation while preserving their malformed subjects.
A lib.rs-only search cannot close the mutator audit.

append_picture, set_run_click and add_chart keep separate local package/store
Arc transactions and their exact delayed assignments. Do not mutate live self
before their current later picture/chart/source failures. Graph-copy helpers
keep a genuine immutable source snapshot while destination fields detach.
Owned import/export stages remain distinct from the source Presentation.
Split package/media short borrows only at the existing helper call. No-op
helpers may still detach before discovering no change. That real cost remains.

Keep staged_package/saved_package/saved_package_read_back/reopen/reread and
from_package_reusing owned OpcPackage boundaries. Clone the underlying package
at the existing stage site. Wrap successful owned ingress/rescan values once,
and install existing local Arc transactions directly. No try_unwrap failure,
Arc<Arc<...>>, early publication or erased stage clone is introduced.

Parsed field-ID vectors are created only by successful real scans or shared
under the exact existing same_bytes predicate. The map has no mutable entry
API. Return Option<&[String]> unchanged. A missing/changed entry executes the
real fallible authoritative scan, never Some(empty) for an error. Call-local
mutable field-ID authoring sets remain separate and retain actual order.

The private master signature is
`fn layout_and_master(&self, layout_index: usize) -> Result<(&CT_SlideLayout, &CT_SlideMaster)>`.
Both borrows come from self. Keep layout indexing, relationship resolution,
master search and original MalformedPart causes, cloning only actual error
text on Err. Actual callers are part_inherited_target_transform,
set_slide_layout's old and new chain calls, and inherited_transform. Their
selected transforms become owned before publication. No borrowed master escapes
or crosses mutation of its owner. Actual placeholder traversal remains.

The source roster is closed at its pinned code. Actual implementation,
all-target compilation, independent microscope, semantic/held/refusal/reopen
and clone/work controls remain pending. B graph/first-error/readback and C
allocator/ID/part/address contracts remain unclosed. F295 provider and F286
same-source mandatory/equivalence/history/calibration/RSS obligations remain.
No partial provider, new edge, status, numerical cap or output delta follows.


## Reviewed narrow relationship uniqueness leaf

Root adopts the finite source direction from
`.claude/scratch/S96.1-design-inputs/f-x299/graph-readback-closure-1`.
REPORT SHA256 is
`daa92fe7151934e0647b9c8b4473b1d9ba8dae46f8722d05e7af3037e65a362e`.
Actual independent review
`.claude/reviews/F-X299-graph-readback-contract-pass-1.md` reports0defects
and0smells for this leaf. This is not complete B, F299 approval or a source lease.

Only in OpcPackage::validate_graph's existing part_rels.values loop, an actual
Relationships::is_as_read true result can omit that set's repeated validate_ids
HashSet check. Its private parsed source is created only by successful real
from_xml after duplicate-ID refusal. The predicate compares complete current
items and actual parsed counter. It therefore proves local current uniqueness,
including multiplicity, without new state or outer-package/model identity.
Absent/changed/counter-mismatched sets retain the exact checker. Keep package
root-ID checking and the current map iteration/error order unchanged.

This callable is shared by in-memory reread, full serialize/ZIP and signature
creation, affecting Word as well as PPT. This is not a PPT-only or warm-only
placement. Preserve every other graph/map/name/content-type, retyping/character,
Field/source, writer, signature and ZIP/reopen check. Relationship to_xml still
runs its own real validate_ids check. Root role-collision and retyped-XML cases
retain actual complete old fallback. Ordered/no-hit PPT replacement retains
staged_package(false), actual current model writers and atomic publication.

Use existing relationship/package/PPT carriers for real parsed unchanged versus
new/changed/duplicate/counter-restored sets, root duplicate and special owner
roles, late forbidden retyped XML, Field/equal-new source and signing first-error
controls. Freeze exact future names/body/count/artifact/list/source guards before
runtime. Count actual skipped HashSet work AND actual complete comparisons and
counter scans. No O(1), total-allocation, throughput, RSS or dominant-cost claim
follows. No new API, cache, cap, flag, module or dependency is introduced.

The existing full HLD worklist remains, with HLD04 and12 covering this leaf and
its shared-consumer proof. The finite whole-contract selection below reconciles general graph and
allocator/address coverage through exact admitted mechanisms and full fallback.
F295/F286 and all original final protocols/riders remain pending. No partial
provider or completion credit is supplied by this reviewed source implication.


## Reviewed local allocation and complete fallback contract

Root selects the finite current-authority allocation mechanism in
`.claude/scratch/S96.1-design-inputs/f-x299/allocator-address-commit-closure-1`.
REPORT SHA256 is
`10bb77febfde991c750b260be0cff45b2dc07b1cd59cb674fc99ab1dc1fe3c0c`.
The actual independent review is
`../reviews/F-X299-allocator-address-commit-contract-pass-1.md`, with zero
defects, smells and nits in that scope. Original failed metadata seals and
later F295 applicability limits remain preserved. No product ran.

Keep all current MediaNamer, chart, note/comment and graph-copy part-name
rules and scans. No persistent high-water mark, public stable-owner API or
new invalidation state is introduced. The concrete optimization is confined
to the existing bulk import loop and existing SlideImportContext. After old
font/comment preparation and before its actual copy loop, scan the current
staged CT_Presentation.slide_ids maximum once, clamped to255. Add private
`previous_slide_id_max: u32` to the existing context. Its sole producer passes
the actual current scalar. At copy's original numeric-ID selection point,
Some(import) uses that scalar and None retains the complete old maximum scan.
Keep checked_add and SlideIdExhausted at their old position after earlier
preflight, comment and part-name work. After successful copy only, read the
ACTUAL inserted record ID and advance the local scalar. Never preallocate IDs,
advance on refusal or publish a successful prefix before final commit.

The source induction relies on the actual loop's layout/graph helpers leaving
root slide_ids unchanged and the copy's sole successful root insertion. Empty
import retains its old early return and no scan. Sparse, duplicate, low and
u32-boundary IDs retain old behavior. Independent add, duplicate and SmartArt
copy keep scans. Removal/reopen/clone/raw replacement use current state on the
next independent call. Part-name rules remain non-equivalent to numeric IDs.

Preserve actual binding generations, scopes, current_path, explicit PartEdit
ordinal-survival proof, physical inventories and prepare/publish order.
Native slide IDs or names never revive removed handles or supply membership.
The existing unchanged_slides_since pointer proof and independent full-owner
walk stay unchanged. No new address cache is needed for this finite mechanism.

Keep every complete current changed-commit, Source, Field, signature,
relationship, graph, writer, ZIP, reread and first-error path as the fallback.
The previously selected parsed relationship uniqueness leaf is the only extra
omission in this packet. It cannot justify general touched-record-only graph
validation. Actual Parsed exact stored-name/allocation/relationship proofs and
changed Field scans remain authoritative.

Controls in existing Native/media/integration/Python carriers compare complete
old/new saved members, actual private Field/source/error state and held/fresh
owners before real maximum-visit assertions. For m copies over n initial IDs,
the proposed maximum visits become n plus m actual inserted-ID reads rather
than the old sum(n+i). This is a source prediction about that unit, not a
whole-call budget, elapsed result or current counter observation. Preserve
late graph/ID exhaustion atomicity, removed-name reuse, foreign/stale handles
and independent debug ZIP/full-inventory oracles.

This selects the finite C mechanism and exact B fallback. The whole-contract
selection below closes design scope, while every actual A6 work/numerical,
F295/F286, source/semantic/scoped/microscope and final oracle gate remains due.


## Whole-contract approval and evidence boundary

Root selects the complete finite A/B/C contract in
`.claude/scratch/S96.1-design-inputs/f-x299/finite-whole-contract-closure-1`.
REPORT SHA256 is
`07181b918ab284f3f43a4d9337db2998bd982352307bd0ace05a4f1146f108d0`.
The actual independent review is
`../reviews/F-X299-finite-whole-contract-pass-1.md`, with zero defects, smells
and nits. Its complete original-scope/A1-A6 disposition, actual ownership and
child-module gateway roster, four master consumers, local import proof,
nonempty field-vector controls and exact unsupported fallback are normative.
Earlier generalized delta wording is reconciled by this finite domain, not by
pretending all graph or writer work disappeared. Existing record/source/media
and live-address reuse receives no new RED or implementation credit.

Before intended work assertions, local controls compare complete models, raw
members, content types, relationships, private Field/source state, first errors
and original/candidate/held owners. Genuine new work must be observed at its
actual sharing/detach, field-vector, master, maximum and uniqueness sites.
Dependency cfg(test) counters are not exported or presumed visible in other
artifacts. Keep all debug ZIP/full-owner work visible. A candidate-only return
type is not predecessor semantic RED. Retain every original numerical and
ordinary catalogue protocol, native/schema/hash/typing/WASM/package/growth
rider and F286 failure. F295 must actually complete its LOCAL provider and be
an integrated ancestor before claim. F299 needs no invented downstream prefix
gate. No source implementation, measurement, completion or release follows
from this design approval.

Local scoped evidence is now actual on the composed source over integrated
F-X296: old baseline8, GREEN controls, mutant-backed remediation, format,
check and strict Clippy, and a clean independent review chain. The adapted
F-X295 presentation clone predicate follows F-X295 plan lines 365 to 370.
Final union obligations remain pending. No provider checkpoint or dependency
completion is created by this amendment.
