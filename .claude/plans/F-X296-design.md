# F-X296, Linearize cell paragraph location and keyed package lookups

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284

Root approved the whole design after the independent L and K/R reviews and semantic closure below. Delivery remains pending and unclaimed. No production lease or completion follows. The frozen proposal input is retained as nonauthoritative evidence under `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1`. Q-S961-03 keeps all26 stories in S96.1, Q04 keeps the original four TOC subjects and proof recovery, and Q05 requires F286 repair before close. No deferral or carry is selected.

F284's actual report is ranking/confidence evidence. Its old later-sprint scheduling recommendations are superseded by Q03, but its source refutations remain. Static loops and clone sites are not measured allocation counts, speedups or universal complexity proofs. Focused count/function diagnostics require a separate reviewed lease. Deciding timings and RSS run after composition, once under the original protocols. No product, native, compiler or oracle execution occurred during drafting.

## Problem

Scalar Native cell_paragraph_story_location at document.rs:40281 clones/serializes then calls modeled_main_cell_route(:23157) for prior AND selected TableCell owners. The plural path(:40493) already builds routes once via modeled_main_cell_routes(:23101), but its complete API is not therefore globally linear. Release binding indexes may avoid scalar fallback and debug may invoke it as an oracle.

Separate key costs are real. OpcPackage.parts/part_rels are public maps(:69), Relationships.items is public(:145). deterministic_part_key(:902) selects lexical minimum of normalized-equivalent names. get_by_id(:622) selects first matching vector entry. Read-package duplicate rejection does not protect later direct public mutation.

## Spec reference

HLD03 Shared Word document operations and Owned publication and causal paths. HLD04 The package and Checked Word operation source ownership. HLD10 Python Word document operations. Preserve F293 physical table/grid and F309 BOM offsets.

## Approach

Retain three explicit substages. L uses one actual scalar lookup transaction, preserving the initial clone, selected cell error before writer, actual writer, complete initial owner scan and entire first legacy route call. Later inventory reuse is conditional on the real reader-effect qualification below. Visit owners in their old source order and stop at the same unrouteable prior owner. Preserve actual paragraph count, control-owned paragraph sorting, fingerprint, complete ContentLocation and final checked snapshot read. Do not substitute the entire plural API if it reads later unrelated paragraphs and changes errors.

The selected K/R immutable phase below preserves public mutable maps/vectors. An exact-key fast path cannot change lexical-min alias results. A retained cache cannot assume a generation which direct public writes do not update. Compatible baseline: retain the old getter fallback. A true multi-lookup immutable phase may build one borrowed operation-local inventory while Rust borrowing excludes mutation, selecting the same ties. Rebuilding an index for every getter is not a bound improvement. Persistent indexing requires the compatibility choice below.

Preserve Relationship next_id, numeric wrap, sparse/duplicate IDs, first-item order and rIdGenerated fallback exactly. The additive borrowed views below are selected. No hidden mutable history is selected. Count actual scalar/key/allocation loops before selecting production changes.

## Additional current-source closure inputs

The authenticated source-only inputs are `.claude/scratch/S96.1-design-inputs/f-x296/compatible-index-closure-1` and `scalar-visitor-closure-1`. Their report hashes are daeba95ec44139389610dfb75375ceda6080105f509a27d034890a480670d05f and231738d3af346a7bba89dd7c4b00a3e2001eb1b342dd6cdaa6a5237e2204f9ed. These are factual proposals, not independent implementation reviews, approvals, measurements or Q06 answers.

L cannot assume scanner purity. Reached typed sdt/revision/simple-field admission and complex-field admission can construct actual Fields, advancing publicly observable source-owner identity even when admission ultimately declines. A private local effect fact must become true before each real typed-admission dispatch. Preserve the initial owner scan and the entire first route, including both owner rescans and its first-needed direct-item reader. Only if all these actual dispatch facts are false may later identical inventories on the same owned immutable XML be reused. Any dispatch retains the exact old scan/nth schedule. No lexical marker inference, admitted==false shortcut or synthetic identity increment is allowed. Final selected span/snapshot readers remain actual. No TableCell means no new direct-item reader. Optional route-map decline cannot turn a later defect into an early error before a valid target.

The separate typed nth traversal can use the existing PhysicalCellNode preorder and a private `physical_cell_addresses(PhysicalCellNode<'_>) -> Option<Vec<*const CT_Tc>>`. Recursively require nondecreasing, in-bounds row/table control boundaries, preserving equal-boundary vector order. Invalid nested boundaries decline the entire affected body item because existing count helpers can count controls which nth cannot reach. Emit a cell before its nested content. Preserve actual old fallback on qualification or fallible allocation decline. Account every output/stack/temporary capacity, and never dereference or retain the raw addresses. The actual cloned candidate owns all cells for the same-call comparison. Reacquire the selected facade cell for its real paragraph count at the old boundary. This is a qualified optimization, not a globally linear method or permission to suppress Source/private reads.

K has two actual immutable repeated-lookup consumers: Word and PPT from_package_reusing. A proposed substantive borrowed PackageLookup in existing OPC files could sort normalized identities and original key borrows, selecting the old lexical-min alias and retaining the actual Arc payload. Its private fields would bind one immutable package lifetime, with optional allocation decline to old getters. Cross-crate use requires a concrete additive doc-hidden public type/method, which is still public and is selected in the closure below. Single getters and mutable consumers retain their actual old costs. R has real immutable PPT lookup loops for an exact first-vector-ID index. A collision-triggered fresh borrowed ID set can remove repeated membership scans within one allocation, but free-first-candidate repeated additions remain quadratic. None of these partial mechanisms silently completes K/R or answers Q06. All original performance protocols still require their actual final outcomes.

## Consumer map

| Rule | Entry points/outputs | Provider/caller | Lifecycle |
|---|---|---|---|
| L | Document::cell_paragraph_story_location(&self,table,row,cell,paragraph)->Result<ContentLocation> | Native edit_cell_paragraph and Python ParagraphLocation::native for run/hyperlink/equation additions | Direct/nested/control, held/fresh/reopen |
| K | OpcPackage get_part/shared/contains/set/remove and rels methods | Same normalized identity/lexical-min selection | Public map mutation, clone/read/save |
| R | Relationships get_by_id/add/external/with_id | First vector match and allocate_id:683 | Sparse/duplicate/mutate/remove/reinsert |

## Behavior contracts and evidence

| Surface | Exact boundary | Source | Discriminator |
|---|---|---|---|
| Physical location | Same kind/part/owner/fingerprint/index/end/error. No ordinal-as-affiliation | Native40281/40516 | Late target after earlier unrouteable owner |
| OPC ties | Exact query still chooses old lexical minimum, even authored aliases with different bytes | package.rs69/902 | Direct map mutation between queries |
| Relationship ties | First duplicate and exact allocation sequence remain | relationship.rs145/622/683 | Sparse/high/wrapped IDs and duplicate removal |
| Numeric/error | Existing usize indices and Result errors, invalid cell before writer | Native40281 | Invalid index plus malformed later source |

## Dependency readiness

Formal dependency remains completed F284 only. F295 has an approved design and remains an unimplemented budget provider, not silently added/removed as a formal edge. Budget acceptance requires its actual contract and evidence. F291/F294 retain comparison ownership, and existing eleven plans/dependencies stay unchanged.

## Acceptance criteria

| ID | Input/setup | Expected | Consumers | Local test | Final gate |
|---|---|---|---|---|---|
| A1 | Early/late nested/control cells | Exact old physical location/errors | Native/Python | cell_locator_one_pass_keeps_physical_routes | Original437/445 |
| A2 | Small/large qualified owner set, with typed-admission/invalid-boundary fallbacks | Later inventory and typed-route reuse only on the proved domain. Required readers, actual identities and old fallback schedule remain | Native | cell_locator_visits_each_route_once | F295/consolidated timings |
| A3 | Authored aliases/direct mutations | Same lexical-min getter/set/remove results | OPC/both families | part_lookup_keeps_authored_ties | Hash/schema/reopen |
| A4 | Sparse/duplicate/wrap IDs | Same first result/generated sequence | OPC/both families | relationship_lookup_keeps_first_and_wrap | Package union |
| A5 | Refusal/no-op | No bytes/scope/held/callback drift | Native/Python | locator_refusal_is_atomic | Installed affected calls |

## Test matrix

| Case | Modes | Expected | Rejects |
|---|---|---|---|
| C1 | Direct plus control-owned tables, same paragraph ordinals | Selected physical owner and untouched neighbors | Grid/visual ordinal mapping |
| C2 | Earlier invalid owner before valid target | Same first refusal | Jump-to-target shortcut |
| C3 | Read unique versus authored aliases | Both retain old ties | Trusted-read flag as mutation epoch |
| C4 | Relationship clone/mutate/reopen | Independent state and first duplicate | Stale persistent index |

## Rejected alternatives

No unconditional exact-key shortcut, public-map generation assumption, history cache, visual merged path, skipped prior-owner read or globally linear plural-API claim. No quiet deletion of K/R scope.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Named route/alias/ID controls | Actual old growing work and exact semantics |
| local scoped | regression | F295 actual-site visits | Different diagnostic rejects repeated scan |
| final sprint | regression | Installed additions/setters and original437/445 | Same consumers and consolidated timing |

**Test gate**: regression plus F-X295 work budgets. Immutable-phase borrowing is the selected K/R mutation authority. Actual provider evidence remains required.

## HLD impact

- docs/hld/03-architecture.md: one-pass physical correspondence.
- docs/hld/04-opc-and-packaging.md: exact alias/relationship ties and chosen index lifetime.
- docs/hld/10-bindings-spec.md: unchanged location/error/handle behavior.
- docs/hld/12-testing-strategy.md: actual route/key/id work and refusal controls.

## Risk routing

Performance, cached facts, compatibility/order, shared semantics and binding rows add actual visits, authored alias/duplicate ties, physical owner agreement, held/fresh/reopen and affected installed consumers. Final schema/corpus/hash/typing/WASM/package checks remain union obligations.

## Hash harness

Expected unchanged, including package bytes, lexical ties, physical identities and ordering. No baseline change.

## Implementation checklist

- [x] Close L source/error schedule and actual one-pass observation. Genuine old W3 RED 124/65, 244/125 and 484/245 cold visits at 60/120/240, current 6/6 cold and 4/4 same-state.
- [x] Select operation-local borrowed immutable K/R lookup with unchanged public mutation.
- [x] Freeze old route/alias/ID/invalid-index discriminators. Genuine old K/R work RED and current OPC11/PPT1 controls.
- [x] Implement only closed stages with full fallback.
- [x] Obtain scoped review/F295 evidence. Current composition33 PASS, format and strict Clippy0, clean independent implementation and affected review chain, recorded in `../reviews/F-X296-scoped-verification.md`.
- [x] Adopt accurate feature-local metadata, pass affected cheap checks and validate the actual scoped final-acceptance handoff against source Head `6472fd0f1448bc3c738f5207f5ce5753bbf2f9f9`.
- [ ] Preserve and qualify final installed consumers, original Issue437/445 timing and RSS, and every final union obligation. Local work bounds alone cannot complete this story.

## Open questions

| ID | Affected rows | Decision/recommendation | Status |
|---|---|---|---|
| Q-S961-06 | A3/A4 | Recommend preserving public collection/owned-field compatibility. Persistent K/R indexes require either a real immutable batch consumer or explicit approved public encapsulation/migration. Equal read packages do not settle it | Approved by the user in the consolidated answer. Technical closure remains required. |
| FACT-A296-1 | A1/A2 | Count actual ordinary binding fallback frequency and resolve candidate clone necessity, without elapsed attribution | Exact source mechanisms selected below. Actual path activation/count evidence remains due during implementation |

## Draft closure and source custody

Backlog test gate, verbatim: regression plus F-X295 work budgets.

Actual current source paths and SHA256 values are in `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1/SOURCE_PINS.json`. Revalidate at claim. The original11 contracts, F291 Equal-output and F294 comparison ownership, F285 numerical protocols and F286 all-mode memory/mandatory-authority obligations remain unchanged. No missing factual discriminator is a user mechanism preference. The selected later closure sections approve the finite design. Actual implementation readiness, proving controls and final acceptance remain required without dropping registered scope.

Q-S961-06 decision. Preserve direct public collection mutation. Pursue only lookup indexes with a proved immutable lifetime.

Qualify the selected Word and PPT `from_package_reusing` operations as
immutable package borrow scopes. The proposed borrowed view must die before
the next mutation of the underlying public collection. Test actual lookup
results after direct alias insertion, removal and replacement between scopes.
For relationship lookup preserve first-vector order, and measure collision
handling separately from free-first-candidate additions. Work for repeated
ordinary additions remains open.

## Complete scalar suffix and exact ordinary carrier

Root adopts the independently reviewed source closure in
`.claude/scratch/S96.1-design-inputs/f-x296/scalar-suffix-source-closure-1`.
The actual review is
`../reviews/F-X296-scalar-suffix-contract-pass-1.md`. It closes the suffix
call graph and preserves the original partial-prefix history.

Use W3's actual 60/120/240-cell construction after its registry and
source-byte setup, before its separate cold/warm story_table_cell loop.
Target the last cell's actual empty paragraph. Keep the original serialized
pieces warm and layout facts cold. Observe the first call without an added
getter, cache reset or warmup. A repeated same-state call is a separate
declared history.

The old cold whole call's conditional source counts are owner scans
2C+4 and item scans C+5. It has one source build, one staging/model clone,
two typed CT_Document clones, Whole outer/core3 and Frame outer/core1.
The extra typed clone is the cached empty-shell frame. The suffix builds
and proves that frame and performs the real staging-paused public writer
comparison. Its debug layout reference scans remain visible. The TableCell
snapshot's direct_body_index returns None before a second source lookup.

For the selected zero-typed-dispatch domain, retain the initial scan and
complete first route, then reuse qualified inventories and the checked
typed address traversal. The unchanged cold suffix then gives six owner
and six item scans. A declared subsequent same-state call instead gives
four and four. Select these source-derived named-site bounds for their
exact qualified histories. Actual qualification and activation must be
observed before accepting them. Count scanner input extents, reader
advances, typed traversal and metadata work separately.

Early selector, direct writer refusal, late paragraph index and late
correspondence stop at their existing boundaries. Nested control and Field
cases keep their actual scope, fragment-reader and constructor work.
Imported opening-copy, changed assembly, whole serialization fallback,
optional layout failure and missing related parts retain their exact
reader/error order and distinct counts. All legitimate declines keep the
old path and its actual suffix. The final checked snapshot is required.


## Selected complete immutable lookup contract

Root selects the finite K/R contract in the authenticated packet
`.claude/scratch/S96.1-design-inputs/f-x296/immutable-lookup-contract-closure-1`.
REPORT SHA256 is
`1a4855a4d7f283549105c50e50594cf8a543aa8472553825c01286d807a95bc7`.
This supersedes the earlier unselected-API and unresolved mutation-authority
alternatives, while retaining their historical source proposals. Public
parts, part_rels and relationship items remain directly mutable. Each index
borrows exactly its current immutable owner for one operation phase and drops
before mutation/move. No persistent index, epoch, payload clone or Source
receipt is introduced. Independent review and whole-design approval are
recorded separately after their actual outcome.

### Concrete K API and lifetime

In existing package.rs, select doc-hidden public PackageLookup<'a> with
private fields `package: &'a OpcPackage`,
`part_keys: Vec<(String, &'a String)>` and
`relationship_keys: Vec<(String, &'a String)>`. Re-export this one concrete
substantive type from existing lib.rs. OpcPackage adds doc-hidden
`pub fn try_lookup(&self) -> Option<PackageLookup<'_>>`. The view exposes:

```rust
pub fn get_part(&self, name: &str) -> Option<&'a [u8]>;
pub fn get_part_shared(&self, name: &str) -> Option<&'a Arc<Vec<u8>>>;
pub fn contains_part(&self, name: &str) -> bool;
pub fn get_part_rels(&self, name: &str) -> Option<&'a Relationships>;
```

Build every row fallibly from actual stored keys. Keep all aliases. Sort in
place by full normalized identity then ORIGINAL stored-key lexical order.
Lower-bound returns the lexical-min original key and its actual map payload.
Exact query spelling does not take priority. No byte parse, graph validation
or relationships fabrication occurs. A returned borrow is of the package,
not the metadata, and still excludes mutation while used after view drop.

Private `fn try_part_identity(path: &str) -> Option<String>` reproduces the
existing normalize_part_name then ASCII lowercase: split only slash, ignore
empty/dot, pop prior segment on double-dot including over-root discard,
prepend slash and preserve all other UTF8/percent/backslash bytes. Fallibly
reserve the segment upper bound and checked max(1,path.len()+1) output bound.
Any construction decline drops the whole partial view. Query normalization
failure invokes the matching OLD getter on the actual package, never a false
missing result. Preserve old fallback allocation/error behavior.

Word from_package_reusing preserves validated_word_package_class first,
then one immutable repeated-read view through main/styles/numbering/settings/
theme/font/properties/note/comment reads. Actual namespace/source/parsers,
identifiers, optional-error handling, LocalCellSource and all exact Arc proof
remain ordered. Finish the preparation block before moving package.

PPT from_package_reusing preserves signature/media/main-type/external gates.
Use one view in its repeated read phase, threading a concrete optional borrow
through existing required_part and actual layout/master/property/note/comment
load helpers. Required_part keeps its original MissingPart cause and position.
Preserve exact stored-key Parsed::same_bytes, Field reuse and source checks.
Never replace those proofs by normalized membership. Outside-phase callers
pass None and use old getters. Drop views before final package ownership move.

### R and collision-local allocation

In existing public relationship module, select doc-hidden
RelationshipLookup<'a> with private `relationships: &'a Relationships` and
`by_id: Vec<(&'a String, usize)>`. Relationships adds doc-hidden
`pub fn try_lookup(&self) -> Option<RelationshipLookup<'_>>`. Its
`pub fn get_by_id(&self, id: &str) -> Option<&'a Relationship>` lower-bounds
exact string ID sorted with original index, returning the earliest ORIGINAL
vector occurrence. No case/numeric/Unicode normalization or duplicate refusal.
Construction decline uses old scans. Borrowing excludes direct mutation only
while live. No new root re-export is needed.

PPT builds at most one ID view for actual presentation relationships at its
old layout resolution frontier and shares it through layouts, masters and
slide loading. Keep per-master layout filtering in vector order, every old
missing/wrong-type/external check at its original position, actual model parse,
notes/comments and stored malformed-master result. Other relationship owners
retain scans unless separately enumerated. An ID view grants no graph authority.

For allocate_id retain the first candidate's actual vector scan. Only after
collision and with further candidates, optionally reserve one borrowed
HashSet of actual current exact IDs. Decline continues the old loop after its
already-consumed first attempt. Keep actual next_id, default0 versus new1,
attempt count, u32 wrap, candidate strings, generated fallback and numeric
success update position. Drop the set before mutation/append. No persistent
allocation state is created. Repeated free-first additions retain old costs.

### Work, storage and decisive controls

Charge actual row capacities times target row sizes plus all owned identity
String capacities, normalization scratch, sort comparisons/bytes and query
work. Package rows contain an owned String AND borrowed String reference.
Relationship rows contain a thin reference AND ordinal. No two-pointer claim
for package rows. HashSet bucket/control/slack and all optional metadata remain
real transient costs in final memory qualification.

The seven exact proposed K/R controls in the retained report are selected in
existing package/relationship/Native Word/PPT modules. They compare old getter
selected identities and full source/output/error state before work assertions.
Cover alias ties, direct drop/mutate/rebuild, first duplicate ID, normalization
allocation decline, real collision sequence/default/wrap, whole Word/PPT
loading first errors and compile-time live-borrow exclusion. Real old linear
work and an extra actual scan supply sensitivity. Count complete named
consumer phases, including build/sort/fallback work. No observed maximum,
O(1) whole-operation claim or elapsed threshold is invented.

The earlier L scalar effect, typed-route, cold6/6 and warm4/4 contracts remain
conjunctive with K/R. They are source predictions to validate, not counters
already observed. All A1-A5, Q06, HLD03/04/10/12 work and risk riders remain.
Actual F295 evidence, scoped source-bound RED/GREEN, implementation microscope,
installed consumer/error/held tests and final unchanged full protocols remain
due. Formal dependency remains F284 only. No production claim follows here.


## Approval and remaining implementation evidence

Root approves the whole L/K/R design after source and semantic closure.
Actual independent K/R review
`../reviews/F-X296-immutable-lookup-contract-pass-1.md` has zero defects,
smells and nits. The scalar and suffix reviews retain their separate scope.
The review's final F295 metadata guard failure remains recorded, including the
exact inverse opening-paragraph reconstruction. No historical source pin was
refreshed. The later canonical K/R selection is a Root adoption, not the
reviewer's old byte identity.

The closure pass reconciled all three substages, exact public additive APIs,
consumer lifetimes, direct mutable collection compatibility, aliases and
first-ID ties, normalized/query fallback, allocator sequence, actual physical
routes, typed reader effects, suffix and first-error schedules. Every A1-A5
has a concrete ordinary caller and discriminator. Q06 is answered. HLD impact,
source-derived work units, storage and final riders remain as specified.

Actual work frequency, scalar activation, source/counter observations,
reserve-decline controls, external Rust borrow/API compilation, scoped checks,
independent implementation microscope and final ordinary timing/memory and
full-union qualification remain pending. These are implementation gates, not
source facts invented as already measured. Actual F295 provider completion is
required for its work evidence. Formal dependency stays F284 only. No source
claim, provider completion or final test pass follows from design approval.

Local scoped evidence is now actual on source map `e8362d0c`: old L and K/R
work REDs, current composition33 PASS including three F-X295 controls,
format and strict Clippy0, and a clean independent implementation and
affected review chain. Final ordinary timing, RSS, installed consumers and the
full union remain pending. No provider checkpoint or dependency completion is
created by this amendment.
