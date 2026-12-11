# F-X300, Reuse bundled fonts and index shaping and layout caches

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284

Root approved the whole contract and exact LOCAL provider gate after the independent source reviews and semantic closure below. Delivery remains pending and unclaimed. No source lease or completion follows. The frozen proposal input is retained as nonauthoritative evidence under `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1`. Q-S961-03 keeps all26 stories in S96.1, Q04 keeps the original four TOC subjects and proof recovery, and Q05 requires F286 repair before close. No deferral or carry is selected.

F284's actual report is ranking/confidence evidence. Its old later-sprint scheduling recommendations are superseded by Q03, but its source refutations remain. Static loops and clone sites are not measured allocation counts, speedups or universal complexity proofs. Focused count/function diagnostics require a separate reviewed lease. Deciding timings and RSS run after composition, once under the original protocols. No product, native, compiler or oracle execution occurred during drafting.

## Problem

bundled_font_database at font.rs:4237 calls data.to_vec for each of32 static faces, totaling9,344,052 source bytes per new deterministic manager. This is not every render: accepted deterministic layout snapshots and caller-font engines already reuse state. Existing normal database is a separate OnceLock. F290 also added permission-dependent invalidation, so sharing mutable manager state would be wrong.

ShapingMemo592 scans a bounded deque newest-first after allocating text at3105. Paragraph cache6518 searches oldest-first with complete model Eq before later context checks. Both already have entry AND byte ceilings, contrary to the static recommendation's implied absence: shaping2048/16MiB, paragraph4096/50MiB. line.rs1696 recounts scalar prefixes. multilingual_break_opportunities4143 invokes ICU then keeps only SA-adjacent boundaries. restart_body_identity3717 serializes a cloned paragraph/table, already memoized within an immutable call.

## Spec reference

HLD15 Deterministic rendering (27), Embedded font inputs and consumer recipes. HLD08 Performance (1553), native font consumption and Word shaping/body rules. HLD03 Word shaping permission and physical body context. HLD12 shaping/cache/restart controls.

## Approach

F stage: construct one immutable bundled fontdb0.23 database per process and clone only its database metadata for each manager. Use the dependency's existing Source::Binary ownership interface to register authentic static slices without Vec copies. fontdb load_font_source203 parses actual faces, in the current entry/collection order, and records the same family fallback/IDs. Do not introduce a new trait: the dyn AsRef source is fontdb's existing required API. Caller/embedded additions modify only the manager's cloned base. System discovery remains a distinct opt-in snapshot. font_data_for_face4245 must reuse authentic shared static payloads without substituting labels or bypassing actual selected face/index/variation/synthesis. Locked dependency source is pinned, not guessed from a newer API.

I stage: add concrete fingerprint buckets referencing the SAME immutable cached entries, alongside the existing eviction queue. No duplicated ShapedText/paragraph AST. Preserve shaping newest-first exact-key lookup and paragraph oldest-first candidate order. Buckets are collision filters only. Paragraph full Eq and subsequent width/view/style/grid/body/script checks remain in their existing order, including transitive private Field reads. Hash/context filtering must not omit an Eq that the old same-fingerprint path actually executed. Caller font overlays, aliases, F290 permission setters, context/transfer, poison, pending-cache promotion and eviction clear/update queue and index together. Preserve byte/entry ceilings and FIFO admission/eviction semantics, account all index/capacity/Arc metadata without silently increasing budgets. Use the selected sorted ordinal index and exact unused-headroom charge below.

T stage: the monotone word-chunk splitter at line.rs1650 carries checked scalar offsets through its actual loop instead of recounting prefixes. The arbitrary hyphenation-range caller1835 retains correct independently derived offsets. Full-segment clone, Unicode multibyte, combining/RTL source ranges and spacing are unchanged. SA stage skips only the ICU call when the actual Unicode linebreak property has no ComplexContext character. Always retain the same UAX14 and final multilingual_break_allowed filter.

R uses the selected successful-writer/current-owner contract below. Actual F298 C-bearing source must be present before its implementation can qualify. RestartBodyIdentityMemo3633 already computes once per call and records Unserializable. Public LayoutInput contains ordinary owned BodyContent, so raw pointer equality across calls or structural Eq cannot replace exact writer identity, private reads or failure behavior. A real immutable F298 block owner may later provide a compatible proof only after its actual contract exists. Until then preserve serialization fallback and keep this registered subgoal pending, not silently complete the story from F/I/T/SA.

No font compression, PDF naming/dedup, public field or parallel feature belongs here. Coordinate F308 decoded immutable font source, F301 caller/media lifetime, F306 engine/resource naming and F290 nominal/pair/body/script rules.

## Consumer map

| Rule | Entry points/outputs | Provider | Lifecycle |
|---|---|---|---|
| Bundled base | FontManager::new_deterministic()->Result<Self>, new(), Engine constructors, Native measure/layout, PPT timeline | Immutable actual bundled database, isolated caller/system overlays | First/second manager, caller/embedded changes and normal opt-in |
| Memo/index | shape_text_with_override3105, paragraph cache6518, pending promotion/transfer | Complete old keys, exact bucket candidate order | Warm/cold, collision, poison, eviction and F290 permission change |
| Text offsets | line split at1650 and range caller1835 | Actual scalar/byte positions | Unicode, full/chunk/hyphenation and source spans |
| Restart | RestartBodyIdentityMemo and retained restart entries | Exact current writer identity, not model/pointer alone | Same input call, changed/private/unserializable block |

## Behavior contracts and evidence

| Surface | Exact boundary | Source | Discriminator |
|---|---|---|---|
| Font construction | Same32 face order, IDs/fallback, actual bytes/metrics, no host discovery | font.rs1509/4237, fontdb0.23:195/203/864 | Two managers and different caller overlays |
| Cache hit | Full key and old first matching candidate. Collision never grants success | font.rs3105/engine6518 | Forced hash collision plus private Field/context mismatch |
| Bounds | Existing2048/16MiB and4096/50MiB remain, index cleared with queue | font592/engine4070 | Oversized insertion, FIFO eviction, pending promotion/poison |
| Source offsets | Same scalar SourceSpan and byte boundaries, no unit conversion changes | line1696/1835 | Multibyte repeated chunks versus arbitrary ranges |
| Restart | Same None/failure and actual Source/private work | engine3633/3717 | Unsupported/raw/Field/unserializable and changed content |

## Dependency readiness

F284 completed. Formal edge remains F284. Current F290 source integrated/reviewed with final acceptance pending, and its permission/key lifetimes must survive. F298/F301/F306/F308 are separate pending providers of possible composition, not presumed complete or new silent edges. F298 now has an approved C owner/occurrence/gateway contract. Actual C-bearing source and artifact applicability remain required before R activation and F300 provider completion.

## Reviewed partial mechanism input

The retained source candidate is `.claude/scratch/S96.1-design-inputs/f-x300/contract-closure-1/REPORT.md`, SHA256 e868110524e7fb803a8eb438a3451b1817ac259d054511d19f454d7b445ee8bd. Independent review `.claude/reviews/F-X300-contract-closure-pass-1.md` reports0defects/0smells within that partial scope. Root adopts these concrete facts into this draft. Whole-story approval, implementation and measured benefits remain pending.

For I, retain the existing payload queue and entry-byte formula. Use a private `Option<Vec<(u64, usize)>>` sorted by fingerprint and original ordinal. None means unprepared, while Some(empty) can record declined index admission. Matching ordinals traverse reverse for shaping and forward for paragraph lookup. Every original same-fingerprint Eq and later context predicate retains its order. Allocate index capacity only from unused existing individual and aggregate charged space, check actual capacity and drop its allocation before any payload queue, admission or aggregate mutation. A declined index uses the unchanged scan and never evicts payloads to make room. Account fixed owner bytes, temporary capacity and actual index capacity separately. Existing entry caps are not physical RSS ceilings. Candidate invalidation and transfer coverage must be implemented before claiming this mechanism complete.

For F, register the original static slices through fontdb's existing Source::Binary interface in the same order, without copying them into Vec for each manager. Keep mutable metadata and caller overlays manager-local. Reuse selected payload bytes only for the actual built-in source Arc, with at most32 lazy process-global selected owners. A caller-only lookup must not initialize the built-in base. This permits a shared selected heap copy, not zero copies. The process roots intentionally survive the last document. All ordinary/private F286 accounting must include their actual payload, metadata and headers. Neither nonactivation nor document drop proves their absence or an omitted endpoint saving.

The selected R contract below closes the proposed owner/Weak/writer API using
F298's approved representation. Actual C-bearing source must still be present
before R implementation can qualify. The current shipping owned LayoutInput
provides no such cross-call authority by itself. F308's future compressed
provider remains separate from F300's current uncompressed contract. No empty,
panic or fallback value may hide a valid-ordinal compressed decode failure.
F300's actual twelve-case LOCAL provider, scoped evidence, independent review
and integrated ancestry are required before F306 claim. Source approval alone
cannot unblock it.

## Acceptance criteria

| ID | Setup | Expected | Consumers | Local test | Final gate |
|---|---|---|---|---|---|
| A1 | Two deterministic managers | One authentic base construction, no repeated bundled payload copy, identical selection | Word/PPT/wasm | bundled_base_is_shared_and_overlays_isolated | Hash/font/package |
| A2 | Same/different/colliding keys and permission changes | Exact same shaped/layout output, candidate order and invalidation | Font/Engine/Native | indexed_cache_keeps_exact_old_hit_and_private_reads | F290/native font consumers |
| A3 | Full/oversized/pending/poison caches | Same admissible bounds and eviction order, no stale index | Engine | cache_index_lifetime_is_bounded | Final memory accounting |
| A4 | Long Unicode chunks and arbitrary ranges | Exact text/glyph/source spans with fewer prefix visits | Word/PPT | scalar_offsets_and_sa_prefilter_keep_boundaries | Deterministic render/hash |
| A5 | Restart current/changed/private failures | Same writer authority and old result/error or real proved shortcut | Engine | restart_identity_never_uses_model_pointer_as_source | Full restart/note/revision corpus |
| A6 | All output routes | Layout/PDF/raster bytes unchanged | Native/Python/CLI/wasm | Focused consumer agreement | Hash49/pixel7 and consolidated measurements |

## Test matrix

| Case | Modes | Expected | Rejects |
|---|---|---|---|
| C1 | Bundled-only, caller override, embedded aliases, normal opt-in | Same order and isolated policy | Shared mutable global manager |
| C2 | Collision, duplicate candidates, role/context/Field mismatch | Old candidate/read order and fallback | Hash-only hit or context prefilter skipping Eq |
| C3 | Boundary and oversize entry, queue eviction/promotion | Index and retained owners released together | Leaked stale bucket/history |
| C4 | SA/no-SA, combining/RTL, hyphenated/nonmonotone ranges | Identical boundaries/spans | Byte-as-scalar or Thai-only heuristic |
| C5 | Same live input versus equal clone/private writer failure | Exact identity/failure | Pointer-as-writer proof |

## Rejected alternatives

No mutable global FontManager, system database in deterministic path, new capability cache, family-name matching, changed cache byte caps, context-index shortcut that omits private Eq, raw pointer restart proof, font compression or PDF baseline delta. No blanket per-render copy claim.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Existing shaping_memo exact/collision/FIFO/bound/poison controls and F290 permission tests | Actual source-based RED then exact output GREEN |
| local scoped | regression | Existing paragraph cache/restart/Unicode carriers plus named cases | Real visit reduction and no authority loss |
| final sprint | regression | Deterministic full render/font/hash and no-default/wasm configurations | Unchanged output and complete font inputs |
| final sprint | regression | Consolidated ordinary measurements | No invented speedup/RSS claim |

**Test gate**: regression with the hash harness unchanged.

## HLD impact

- docs/hld/03-architecture.md: immutable font base versus manager/cache ownership.
- docs/hld/08-rendering-spec.md: exact cache candidate order, offsets and restart authority.
- docs/hld/12-testing-strategy.md: actual visits, collisions, invalidation and final corpus.
- docs/hld/15-build-and-toolchain.md: immutable bundled database while deterministic policy remains host-free.

## Risk routing

Layout/shaping, bundled assets, cached facts, shared semantics and performance rows add exact font bytes/order/license/package, deterministic render/hash, collision/eviction/private-read and lifecycle controls. No-default, wasm and full font/oracle/typing/package riders run once at final union. No new feature or dependency selected.

## Hash harness

Expected unchanged for every layout/PDF/raster/source result. F290 intentional rule changes remain their own prior labeled delta, not a fresh F300 baseline. F306 alone owns PDF renumber/dedup.

## Implementation checklist

- [x] Pin dependency source and actual base/selected-face copy sites.
- [x] Select the exact queue/index representation and unused-headroom accounting below.
- [x] Preserve all invalidators, key order and Field/private work.
- [x] Close both scalar-offset consumers and SA property predicate.
- [x] Close real restart authority or retain the unqualified pending substage.
- [ ] Obtain source-sensitive local proof and final unchanged output/font union.

Checklist note, 2026-11-13, claude INT at batch integration: the local items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f300-claude-impl-1` (VERIFY-SCOPED.md, RUNS.json runs 000 to 153), with source-sensitive local proof in LOCAL12 and the amendment 2 legs. The final unchanged output and font union stays pending at the sprint gate, although the composed tree already matched the tracked hash baseline and golden pixels.

## Open questions

| ID | Affected rows | Recommendation | Status |
|---|---|---|---|
| FACT-A300-1 | A2/A3 | Preserve exact index ownership, capacity admission and candidate order | Closed by the selected whole contract below. Actual execution remains due |
| FACT-A300-2 | A5 | Actual current C owner, first successful writer and qualified Weak sidecar | Closed by F298 approved source contract and selected R callable below. Actual implementation remains due |
| FACT-A300-3 | A1 | Authentic current uncompressed source ownership, preserving F308 future composition | Closed for F300 current uncompressed provider. F308 owns its separate compressed/lazy qualification |

## Draft closure and source custody

Backlog test gate, verbatim: regression with the hash harness unchanged.

Actual current source paths and SHA256 values are in `.claude/scratch/S96.1-design-inputs/static-design-batch-a-1/SOURCE_PINS.json`. Revalidate at claim. The original11 contracts, F291 Equal-output and F294 comparison ownership, F285 numerical protocols and F286 all-mode memory/mandatory-authority obligations remain unchanged. No missing factual discriminator is a user mechanism preference. The selected later closure sections approve the finite design. Actual implementation readiness, proving controls and final acceptance remain required without dropping registered scope.


## Restart-owner partial closure and retained finding

The source-only candidate in
`.claude/scratch/S96.1-design-inputs/f-x300/restart-owner-contract-closure-1`
adds a concrete success-bound immutable-owner direction, with strong and Weak
custody alternatives. It is not adopted as a closed implementation contract.
Actual independent review
`.claude/reviews/F-X300-restart-owner-contract-pass-1.md` found1defect,
0smells. Its author-attribution-only correction and original review bytes are
retained in `f-x300/restart-owner-review-1` under the same scratch directory.
No verdict or source evidence was rewritten.

D1: under C's proposed Vec<Arc<BodyContent>>, the helper's &BodyContent
parameter erases the current outer Arc. It cannot supply the actual second
Arc handle for ptr_eq or bind a new Weak to the actual successful writer.
The matching/memo/constructor path must carry that real owner explicitly.
V's proposed variant payload Arc has a different callable surface. Neither
representation is selected, and no raw address, reconstructed Arc or shadow
registry repairs the authority gap. A separate successor preparation is pending.

The qualified direction keeps fingerprint-first matching and the actual fresh
CT_Document single-block writer SUCCESS before any retained key. A proposed
plain Field/property/raw/control-free domain must preserve every old failure
and use the old writer for all other inputs, dead/different/equal-new owners
and uncertainty. Actual source/resource preparation still runs. Projection
must inspect first and detach only a genuinely changed payload, then bind the
postprojection owner. None of that implementation or activation is observed.

Weak keeps backing allocation storage after the value drops and changes
get_mut/make_mut behavior. Strong retains real transitive payload. Neither is
free. Exact key location, fixed size, live/dead allocation charge, unused-slack
admission and clear/transfer/drop roster remain unselected and block approval.
Inline None handles can change existing admission. F286 must count actual new
production roots and no-Weak/COW controls without changing its comparator or
hiding ownership as mandatory history. The failed28-ID/302-byte observations
remain failed. This input supplies no completed F300 provider for F306.


### C-only affected D1 closure

The separate successor `f-x300/restart-owner-contract-closure-2` under the same
design-input directory preserves the prior packet and review. Its REPORT digest
is `cc77ba9bf589a2c99ace71af33710f102b5821dbc8ddc30f2d092ed51bbbc7f5`.
Actual independent affected review
`.claude/reviews/F-X300-restart-owner-contract-pass-2.md` reports0defects
and0smells and closes D1 only for the hypothetical C callable composition.
Root adopts that bounded closure. Prior1defect, raw attribution correction and
preseal metadata-drift failure remain retained, without retroactive cleaning.

Under C only, all three matching sites, memo compute/identity/take and entry
constructors receive the actual current postprojection &Arc<BodyContent> from
the immutable input iterator. The memo stores no owner. Fingerprint/value writer
and note reads deliberately use owner.as_ref only after the substantive caller
retains the real owner borrow. A shortcut is eligible only for NotComputed,
never an already observed Computed/Unserializable or missing slot. Key creation
uses the original current owner only after actual writer and complete entry
success, subject to the still-unselected storage/admission rule.

C's fallback writer must retain its old deep BodyContent clone inside the
necessary Arc::new wrapper for C's vector. That temporary writer allocation is
not the owner key and its extra cost is part of C's ordinary baseline. Existing
context/source/resource/Field/error and constructor order remain authoritative.
V stays a distinct unselected alternative. The callable gap is closed as a
source contract. Representation, exact charge/location/lifecycle, projection
implementation, activation, actual equivalence/work/ownership controls and
whole F300 approval remain pending. No source lease or provider credit follows.

The independently reviewed storage successor in
`../reviews/F-X300-restart-storage-contract-pass-2.md` seals ordinal rows
once at production. Apply the actual prefix and suffix mapping, sort the
optional rows and reject ambiguous ordinal sets before publication. Each
matcher can then binary search the sealed rows and use its existing fallback
on a miss or failed owner proof. Count the producer remap, sort and seal as
well as matcher comparisons in the work controls.

Charge the fixed Engine field, actual row capacity and conservative backing
reservation with checked arithmetic. For homogeneous C use row count times
the verified C backing size. For mixed V use row count times the greater of
the two verified backing sizes. An absent sidecar still occupies its fixed
Engine field. Both V proofs are required, and optional metadata declines if
proof or arithmetic fails. This resolves the reviewed repeated scan and
repeated sum defects in the proposal. Representation selection, exact
constructor and target backing proofs, and observed memory remain pending.

### Selected restart owner direction after Q07

Q07 authorizes the shared BodyContent vector migration. Root selects the
C-only Weak sidecar direction for the next technical closure pass. It uses
the actual postprojection Arc<BodyContent> allocation and the reviewed
sorted ordinal lookup and conservative homogeneous backing reservation.
This selects an internal mechanism. The F-X298 owner and occurrence
contract still has to close before this design can be approved.

Use the complete plain paragraph/table predicate in the reviewed owner
proposal. Its successful original writer and complete restart entry must
precede key creation. Keep all other values, failed writers, dead owners,
different allocations and already observed memo outcomes on their existing
paths. Weak metadata can retain backing after payload drop and can affect
make_mut, so include both effects in actual controls and charging.

For projection survival, inspect the immutable block before requesting
make_mut. Only a block satisfying the complete plain predicate can skip a
projection helper whose actual plain path has no fallible operation or
mutation. Preserve actual resource validation and the read selection first.
Bodies needing revision, Field, note or drawing projection retain their
existing substantive helper order. Bind keys to the resulting real owner.
Close every reached projection branch and actual allocation charge in the
next source pass. No same-value or payload-pointer substitution can create
the selected owner proof.


## Selected C-only projection and request reservation

Root selects the finite current-owner/projection/charge contract in
`.claude/scratch/S96.1-design-inputs/f-x300/c-weak-projection-charge-closure-1`.
REPORT SHA256 is
`d97db2dac24648d0628593733ea461a66fc824881c6e353ebb14a2084aaddd23`.
Actual independent review
`../reviews/F-X300-c-weak-projection-charge-pass-1.md` has zero defects,
smells and nits in that new scope. Prior owner/storage findings remain retained.
This canonical selection supplies no runtime, whole approval or provider gate.

Select only one private Engine sidecar
`Option<Vec<(usize, Weak<BodyContent>)>>`. No V owner, strong payload mirror,
inline per-entry optional key or second AST is added. The owner is the actual
postprojection Arc slot in F298's one body vector. All three actual matching
callers and constructor/memo helpers receive `&Arc<BodyContent>`, forwarding
the real current owner rather than rebuilding one from equal contents.

Engine qualification exhaustively destructures current paragraph/run/table/
row/cell fields. Paragraphs have no properties, hyperlinks, ranges, bookmarks,
raw XML, controls, revisions, equations or ruby. Runs have no properties, raw
XML/positions or alternate drawings and contain only Text. Tables/rows/cells
have no properties/control/raw data, and cells contain only such paragraphs.
ContentControl, RawXml and nested tables never qualify. Do not use `..` to
auto-admit future fields. This plainness grants no Source or writer success.

Preserve the actual Native model clone, OUTER mutable model opening-token
invalidation, source scans, physical binding, resource/Field/error policy and
transactional publication. Within reached Native and Engine projection helpers,
inspect the actual shared payload before make_mut only for this proved no-op
subset. Nonplain branches keep their old helper/reader/mutation order. Retain
real even-header and inherited-section handling, full textbox source scan,
physical/semantic projection, Engine resource/selection work, reference second
pass and page-note retries. Those passes must use the same current input owner.
Plainness cannot force restart eligibility or suppress actual note guards.

First run the actual old identity writer, current note/paint guards, complete
entry construction and old payload admission. Only then associate an eligible
fresh row with that exact current owner. Failed writer/preparation/admission
creates no key. Prefix/suffix carry only old successful associations. The memo
itself retains no owner and a hit does not fabricate a writer event.

Retain the reviewed sorted actual-ordinal vector and once-per-replacement
sort/seal. Each match keeps fingerprint first and only a NotComputed slot may
binary-search its associated retained ordinal. Upgrade Weak temporarily and
hold it through ptr_eq with the actual owner, then drop it before returning.
Dead/different/equal-new/nonplain/unknown or previously computed/failed cases
run the exact old memo/writer path. Keep all six queue seams, payload-first
admission, pending promotion, compatible transfer and context/permission/error
clears. Optional metadata failure cannot change payload eviction or acceptance.

Root explicitly selects a logical allocation REQUEST reservation, not an
allocator-physical or RSS ceiling. For the authenticated pinned native Arc
implementation use checked Layout prefix(size16,align8) extended by the ACTUAL
compiled BodyContent layout, padded to alignment, giving A_C. No enum size is
guessed. Other target/compiler/constructor domains need corresponding source
applicability before activation. Unknown proof declines only optional keys.
No additional build script or public runtime configuration is introduced.

For n rows, actual capacity c, row size R and fixed optional-field size F,
charge checked `Q = F + c*R + n*A_C`. Aliased rows each reserve A_C, and dead
Weak rows retain their reservation. Physical evidence separately counts one
unique backing and every edge. Q plus the old stored payload/aggregate scalars
must fit the same64MiB and5,216 entry limits after unchanged payload admission.
Do not subtract shared payloads or perform a deep census on each insertion.
No-slack/overflow drops only metadata. Actual fixed Engine storage exists even
for None and remains visible in physical/capacity evidence.

The selected report's finite controls require actual owner survival through
each source/projection stage, changed/nonplain detach, reference/note retries,
first-success attachment, real hit/fallback/writer sensitivity, ordinal work,
actual target layouts and overflow boundaries, Weak effects on get_mut/COW,
last-strong payload death and final Weak backing release. Those observations
are implementation evidence, not approval prerequisites invented as executed.
All F/I/T/SA acceptance remains conjunctive. F298's whole contract and actual
migration, the genuine provider gate for F306 and every F286 failure/equivalence/
history/calibration/RSS obligation remain pending. No source claim follows.


## Approved whole F/I/T/SA/R contract and LOCAL provider gate

Root selects the whole closure in
`.claude/scratch/S96.1-design-inputs/f-x300/whole-contract-provider-closure-1`,
REPORT SHA256
`abc7bc802484283c3266bbe5f54d2b404cf69f7c8aff5c673460a4418fdf1d82`.
Actual independent consolidation review
`../reviews/F-X300-whole-contract-provider-pass-1.md` has zero defects,
smells and nits. Earlier index/font, owner, storage and projection reviews
keep their original bounded scopes and all findings remain retained.
This selection resolves earlier draft blocking alternatives. It does not
claim that any proposed source, producer, counter, layout or test already ran.

### Exact source ownership and index seams

In existing font.rs select one private process OnceLock containing:

```rust
(
    fontdb::Database,
    Vec<(Arc<dyn AsRef<[u8]> + Send + Sync>, OnceLock<Arc<[u8]>>)>,
)
```

Initialize from all32 original static slices in their existing order through
actual fontdb load_font_source(Source::Binary(Arc::new(static_slice))). Store
that SAME Binary Arc in the table. Real face parsing/index/metadata/IDs and
family defaults remain. Existing bundled_font_database returns a metadata
clone and font_data_for_face keeps its old signature/selected index. Per-manager
base/db/overlays/cache/F290 permission stay separate. Selected Binary lookup
uses outer get, never get_or_init, so caller-only construction cannot initialize
builtins. Match actual source Arc before once-per-source selected materialization.
Other sources keep old fallbacks. Process roots survive document drop and their
real payload/header/table costs remain. F308's future ordinal helper is not
implemented by this story and cannot substitute a failed decode or false source.

Keep payload queues and use the selected optional sorted `(fingerprint,ordinal)`
vectors. The exact private functions are ShapingMemo::discard_lookup_index,
prepare_lookup_index and Engine::discard_paragraph_lookup_index,
prepare_paragraph_lookup_index. None is unprepared, Some(empty) is optional
refusal/empty, nonempty is complete. Keep all same-fingerprint Eq/read order,
newest shaping and oldest paragraph candidate selection. Context predicates
which follow Eq do not move ahead of it or enter the hash key.

Charge actual vector capacity and only unused old individual/aggregate space.
Preserve2048/16MiB,4096/50MiB and aggregate64MiB/5,216 limits and old payload
admission/eviction. Drop index allocation before every actual queue/context/
permission/source/rebuild/pending/restart headroom mutation in the selected
roster. Optional decline retains old payload and old scan. Whole-Engine transfer
uses only existing complete context/permission admission and carries unchanged
index/queue together. No stale-index repair after partial Eq is allowed.

### Scalar and break caller closure

The real monotone loop is in oxml-layout/src/line.rs and has BOTH plain
split_text_subsegment and MultilingualText split_hyphenation_item branches.
Select a final private `source_range: Option<(u32,u32)>` parameter at these
existing seams. It carries already checked relative scalar start/end when
Source is present. Arbitrary fitting ranges pass None and keep their old
independent derivation. Checked cursor/conversion uncertainty falls back to
that derivation, with original casts/SourceSpan additions, never a new error.
Full-segment clone and no-source routes retain their old early behavior and
acquire no unnecessary source scan. All shaping/spacing/context work stays.

At font.rs multilingual_break_opportunities, skip only ICU construction when
actual Unicode linebreak properties contain no ComplexContext. The existing
ICU set then cannot pass its two-sided predicate. Always keep UAX14 and final
multilingual_break_allowed. Any SA char retains the whole old ICU path.
No script/family approximation or new segmentation policy is selected.

### Complete R callables and applicability

All three actual matching traversals pass the current prepared-input Arc.
Use this exact existing-method signature:

```rust
fn matches_memoized(
    &self,
    owner: &Arc<BodyContent>,
    current_index: usize,
    memo: &mut RestartBodyIdentityMemo,
    retained_index: usize,
    owner_rows: Option<&[(usize, Weak<BodyContent>)]>,
) -> bool
```

The current index addresses the memo and the retained index addresses the
actual sidecar association. Constructors for_content_memoized and
for_content_with_identity and memo compute/identity/take_identity receive that
same owner. Old value fingerprint/note/writer functions receive owner.as_ref
only after the owner still exists. No external row lookup searches an erased
payload or guessed ordinal. The memo retains no owner.

Keep the complete selected plain predicate, actual Native/Engine projections,
first successful writer/note/entry/payload admission, sorted once-per-replacement
association and temporary Weak upgrade rules. Matching requires fingerprint
first and NotComputed before the optional key. A hit supplies no new memo bytes.
All unqualified/private/failed/missing cases retain actual old work.

Select private pure
`fn restart_owner_backing_request_reservation() -> Option<usize>`.
Its supported branch is current source-qualified aarch64/macos/64-bit with
pointer atomics. Build the two actual AtomicUsize layouts with minimum
alignment2, require actual atomic size/alignment8/8, extend by actual
BodyContent Layout and pad with checked arithmetic. Other target branches
return None and use the old writer without owner keys. This does not restrict
the font/index/scalar optimizations or change output on those targets.

The code computes a declared logical reservation. Exact std allocation-request
interpretation is qualified per actual compiler/library/constructor artifact,
not detected by a fictional compiler-version cfg, runtime subprocess, hidden
flag, build script or MSRV increase. Preserve Rust1.93 compatibility. Actual
layout values/source applicability remain required at implementation and release
qualification. Another artifact cannot inherit a physical request/RSS claim.
The selected scalar Q=F+c*R+n*A_C, alias/dead-Weak reservation and old payload-
first quotas remain as above, without repeated deep census or payload eviction
for keys. Constructor, six addition seams, retries, errors, context/permission
clear and compatible transfer remain the complete lifecycle worklist.

### Approved finite LOCAL roster

Adopt all subcase predicates in the selected report for these12 exact names.
Eight are proposed new tests, four are actual existing regression anchors:

| Kind | Exact existing-carrier test |
|---|---|
| New font | font::tests::fx300_bundled_base_and_selected_owners_preserve_isolated_sources |
| New font | font::tests::fx300_shaping_index_preserves_candidate_order_and_payload_bounds |
| New line | line::tests::fx300_scalar_cursor_preserves_chunk_and_arbitrary_range_sources |
| New font | font::tests::fx300_sa_prefilter_preserves_breaks_and_counts_actual_segmenter_calls |
| New Engine | engine::tests::fx300_paragraph_index_preserves_eq_order_and_lifecycle |
| New Engine | engine::tests::fx300_restart_owner_success_fallback_and_sorted_storage |
| New Engine | engine::tests::fx300_restart_weak_charge_cow_and_lifecycle |
| New Native | document::tests::fx300_native_projection_preserves_actual_plain_owners |
| Existing font | font::tests::issue290_pair_permission_is_exact_and_invalidates_only_changed_work |
| Existing Engine | engine::tests::issue290_permission_change_invalidates_owned_work_and_transfer_is_conditional |
| Existing Engine | engine::tests::memoized_restart_identity_keeps_exact_bytes_authoritative_after_fingerprint_match |
| Existing Native | document::tests::deterministic_render_is_independent_of_system_fonts |

Font and line carriers are existing oxml-layout files, Engine is existing
rdocx-layout/src/engine.rs and Native is existing rdocx/src/document.rs.
No new file/test binary/export is introduced. Native inspects its actual
projection slots. Engine separately observes its private prepared input,
second/reference/note passes and sidecar. No cross-crate cfg(test) access is
assumed. Raw exact membership and every subcase outcome are required.

The font-base control uses a fresh child of the SAME actual test executable
with the exact selected test name and cfg(test)-only recursion guard. It must
actually run the cold assertions, preserve child argv/raw result and never
retry a failure to obtain a favorable OnceLock state. Parent/child is one
unique test name. Caller-only noninitialization,32 authentic metadata/byte
rows, selected owner once and all overlay/permission isolation are conjunctive.

Index controls prove old candidate choice/Eq trace, all invalidators and old
quota/FIFO/pending/transfer outcomes BEFORE actual build/sort/search counts.
Scalar/SA controls compare glyphs/source ranges and complete break sets for
plain/multilingual/arbitrary/full/empty/no-source and mixed Unicode cases.
R controls cover all three traversals, first writer/guard success, equal-new/
dead/nonplain/Field/raw/invalid/writer failure, sparse/moved/duplicate ordinals,
reference/note eligibility, actual target charges/capacities/overflow/no-slack,
real production Weak without an added observer, COW/get_mut and actual payload/
backing death. Negative eligibility is not a forged positive activation.

Use genuine old work where source-compatible, or a clearly labelled same-C-
source sensitivity patch restoring the actual old writer/scan. Semantic success,
first errors, mandatory/private/source/held agreement precede intended RED/GREEN
work assertions. No missing method, failed setup, token entry counter or source
reading is an observed test result. Source-derived bounds require actual
activation/capacity/source evidence, not an invented observed-max threshold.

The F306 prefix opens only after whole F/I/T/SA/R source plus HLD03/08/12/15,
these12 actual names/subcases, applicable scoped checks/strict affected lint,
source/config/producer/artifact custody and independent0D/0S implementation
microscope have passed. Root must integrate its exact source ancestor before
F306 claim. F300's formal dependency remains F284. Actual integrated F298
C-bearing source is a source-readiness condition, not an added formal edge.
The plan stays approved with all final riders pending at a genuine LOCAL prefix.
Final AS_BUILT/SPRINT_TRACKER wait for real final acceptance.

Full original hash49/pixel7, font/native/Word/corpus/schema/typing/package/
no-default/WASM, repaired F28631/30 mandatory/private/omission/activation/loan/
history/calibration/RSS and original consolidated timing protocols remain
required after all performance composition. No source change, test pass,
provider completion, numerical gain or sprint closure follows from this approval.


## Selected F308 composition and shared process-root qualification

The approved F308 contract supplies exact crate-private register_bundled_faces,
registered_bundled_ordinal and bundled_font_source callables in bundled_fonts.rs.
F300 alone retains its selected actual static-source registration and raw
selected-owner table. With F308 actually integrated, the cold F300 base uses
that actual lazy registration, while selected retrieval recognizes the SAME
registered Binary owner and gets its one decoded slot. Remove the duplicate
raw selected-owner table in the composed build. No F308 dependency edge or
claim of already-implemented source is added. Requalify affected actual LOCAL
controls by changed source/config, preserving their exact semantics and final
debt. The new process roots share F286's separately named BundledFontSources
omission/census amendment. Preexisting NORMAL_FONT_DATABASE discovery stays
unchanged and separately counted, never claimed as new-root savings.

## INT amendment 2: budgeted index build with an old-order probe, 2026-11-12

Drafted for S96.1 from microscope pass 1 D1 (`s961-f300-claude-impl-1/reviews/F-X300-microscope-pass-1.md`, sha256 9319986b) and the rejection of version 1 (`AMENDMENT.md`, sha256 28641d9b) by `F-X300-amendment-contract-pass-1.md` (sha256 cf0f4960, 7 defects, 4 smells, 2 nitpicks). Version 3 answers contract pass 2 (`F-X300-amendment-contract-pass-2.md`, sha256 c8d65d0b, 1 defect, 2 smells, 4 nitpicks), which confirmed the rule and the bound. Section 14 closes pass 2 by finding ID. Version 2 (`AMENDMENT.v2.md`, sha256 7e7eefd9) is kept unchanged as history. Version 3 replaces versions 1 and 2. Adopted by the claude INT on 2026-11-12 after contract pass 3 (`F-X300-amendment-contract-pass-3.md`, sha256 fbd10f6a, 0 defects, 0 smells, 2 nitpicks, both applied here). The three contract passes are retained as `.claude/reviews/F-X300-amendment-contract-pass-1.md` to `-pass-3.md`. Adoption supplies no implementation or evidence.

### 0. Pins

| Object | Identity |
|---|---|
| Plan | `.claude/plans/F-X300-design.md` sha256 57d59a26 (539 lines) |
| Adopted whole REPORT | `.claude/scratch/S96.1-design-inputs/f-x300/whole-contract-provider-closure-1/REPORT.md` sha256 abc7bc80 |
| Reviewed `font.rs` | sha256 ede2c8fc14e1, listed in `pass0-FINAL-SHA256SUMS.txt`. For version 3 it was rebuilt as Base 6a05cd80 plus lines 1 to 956 of the frozen `pass0-FINAL-full-vs-Base-6a05cd80.diff` (sha256 54bfb6c7) in `/private/tmp/s961-f300-amd3-src`, then removed. The unprefixed `FINAL-full-vs-Base-6a05cd80.diff` was regenerated by the worker at 21:41 (now sha256 5f309d29) and no longer yields the reviewed blobs |
| Reviewed `engine.rs` | sha256 ed560171b90d, rebuilt for version 3 from Base plus lines 1343 to 3144 of the same pass0 diff |
| Reviewed HLD | 03 sha256 31770ef2, 08 sha256 afd5fbef, 12 sha256 18826797, rebuilt the same way |
| Live worker at drafting | `font.rs` af9e8782, `engine.rs` 838fb871 (changed at 21:39 by the running P1 remediation), HLD 03 3a536c9e, 08 afd5fbef, 12 a6f7b049 |
| Std sources for the bounds | Rust tag 1.97.1, `core/src/slice/sort/unstable/{mod,quicksort,heapsort}.rs` sha256 23fa044f, 8fc55e11, 6e126fcf, `shared/{mod,pivot,smallsort}.rs` sha256 d3ef4c87, 09788115, 7ab638f2, `slice/mod.rs` sha256 737a95f3. Copies in `amd2-check/std-1.97.1-sort/` |
| Standalone check | `amd3-check/check.rs` (version 2's `amd2-check/check.rs` plus the 6578 restart drop, the error-path leg and three tail and restart mutants), built and run under `/private/tmp/s961-f300-amd3-check` with rustc 1.97.1 and 1.93.0, no cargo, then removed. `check.rs` sha256 4ad9ab1d. The 1.97.1 and 1.93.0 outputs on Base HLD 08 are byte identical (sha256 e091304a), and the reviewed HLD 08 output is sha256 49f3326a. Digests and argv in `amd3-check/SHA256SUMS.txt` and `amd3-check/ARGV.txt`. Version 2's `amd2-check/` is kept unchanged |

Every line cited in `font.rs` or `engine.rs` is a line of the reviewed blob. In the live worker files production lines of `font.rs` are unmoved, the L2 test sits 5 lines higher (L2 starts at 4813, not 4818), and `engine.rs` lines sit 29 or 30 lower (the discard body is at 7218, the L5 test starts at 18902, its `38` assertion is at 19012).

### 1. Problem

Plan line 386 drops each index before every queue, context, permission, source, rebuild, pending or restart headroom mutation, and the reviewed lookup callers (`font.rs:3208`, `engine.rs:6872`) rebuild on the next lookup. Shaping inserts on every miss (`font.rs:3283`, drop at 692) and paragraph staging drops (`engine.rs:7344`). On the microscope's word stream the check reproduces the production counts exactly (32,576 lookups, 10,870 misses, 39,950,798 old scan visits, 10,869 rebuilds) and gives 248,062,925 units for the reviewed route, 6.21 times the old route. Version 1's lazy rule fails on cheap hits (pass 1 D1). On the D1 cycle stream the check gives 12.34 times the old route for version 1.

### 2. Designs evaluated

**(a) Visit budget plus old-order probe. Selected.** The drop rule stays. A per-memo count of actual old-scan visits since the last drop gates the build, and the gate threshold is a proved ceiling on the build's own rows plus sort comparisons. After a build, each lookup first runs the old order over a fixed window of `L` entries and only then searches. Diff per memo: one `usize` field, one reset statement inside the discard body, one gate condition at the lookup caller, the probe and an ordinal bound on one of the two `partition_point` predicates. About 40 to 60 production lines in total. Proved factor 2 per drop phase (section 4), real reduction on lookup-heavy phases (section 4.5).

**(b) Incremental index maintained on insert and eviction. Rejected.** A sorted vector with `insert` and `remove` costs a memmove of up to n rows per mutation, a `BTreeMap<(u64, u64)>` allocates per node, and a hash map of fingerprint to sequence ids is O(1) only in expectation. Every form supersedes plan line 61 ("drop its allocation before any payload queue, admission or aggregate mutation"), lines 384 to 388 (charge only unused space, drop before every mutation), lines 389 to 390 (transfer and no stale repair, since incremental update is a repair of a mutated index), REPORT:44 and REPORT:48 (build on lookup, drop before admission) and the whole REPORT:50 roster, which would change from drop sites to update sites. It would let the index and new payload coexist during admission, which the approved charge contract forbids. It still needs the probe, because a newest hit costs 1 old visit against `P(n) + 1` indexed comparisons. It still needs a full build after any decline or headroom drop, so the build cost problem returns. Not acceptable without a new user decision on the charge contract, and it is the larger diff.

**(c) Remove one or both indexes. Rejected.** Factor 1 trivially, but it deletes the I stage that the story title names ("index shaping and layout caches"), a scope reduction that `.claude/commands/design.md` requires to be an explicit decision with a backlog update. Line 105's "real visit reduction" would then be met only by the T and SA stages (A4, "fewer prefix visits"), and I would claim none. A warm relayout of 4,096 paragraphs would stay at 8,390,656 visits against 549,214 under (a) in the model. Design (a) meets a provable bound with real reduction, so (c) is not needed.

**Rejected variants of (a).**

- Version 1's `T(n)` lookup count. Pre-build lookups can be 1-visit hits (pass 1 D1).
- Pass 1's example budget `n * (ceil(log2(n + 1)) + 2)`. It is an observed-max threshold, which plan line 508 forbids, and the check finds measured rows plus sort above it at 2,803 of 4,095 sizes, for example 63,374 against 57,330 at n = 4,095.
- A credit carried across drops. It still bounds the whole stream, but loses the per-phase bound and makes the per-site reset legs meaningless.
- No probe. A newest or oldest hit then costs up to 27 times the old route.
- `L = 2P`. It lowers the depth-25 hammer ratio to about 1.5 but adds probe work to every indexed miss, and the build term still sets the factor at 2.

### 3. Selected rule

#### 3.1 Definitions and constants

- `n` is the current indexed queue length: `ShapingMemo.entries.len()` (at most `SHAPING_CACHE_MAX_ENTRIES` = 2,048, `font.rs:726`) or the retained `Engine.paragraph_cache.len()` (at most `PARAGRAPH_CACHE_MAX_ENTRIES` = 4,096, `engine.rs:4351`). Pending rows are never indexed.
- A phase is the interval between two consecutive calls of the memo's discard function.
- Invariant used by the proof: no lookup runs between a queue mutation and the discard call that precedes it. Most mutations follow their own discard. The paragraph queue is also changed at `engine.rs:4955`, 4958 and 4996 without one of its own, but those run in the layout tail after the 4942 discard and the publish discards, and the next lookup on that queue follows the next layout's 4807 discard. The shaping queue changes only in `insert`, `clear` and `retain_current_fonts`, each after its discard.
- `P(n) = 2 * (ceil_log2(n) + 1)` with `ceil_log2(n) = n.next_power_of_two().ilog2()`, the exact predicate calls of two `partition_point` calls (Lemma 2).
- Probe lengths: `SHAPING_INDEX_PROBE_LEN = 24 = P(2048)` in `font.rs` and `PARAGRAPH_INDEX_PROBE_LEN = 26 = P(4096)` in `engine.rs`. Each sits beside its cap with a compile-time check, `const _: () = assert!(PROBE >= 2 * (CAP.next_power_of_two().ilog2() as usize + 1))`, so a cap change cannot silently break the proof.
- Build budget: `fn index_build_budget(rows: usize) -> usize { rows.saturating_mul(6 * (rows.ilog2() as usize + 1)) }`, that is `B(n) = 6 * n * (floor(log2 n) + 1)`. One private copy in each file. `rows > 0` holds at every call (the gate requires `rows > probe`).
- New private fields, both `usize`, initialised to 0: `ShapingMemo::scan_visits_since_drop` (in `ShapingMemo::new`, `font.rs:602`) and `Engine::paragraph_scan_visits_since_drop` (in the single struct literal of `Engine::with_font_manager`, `engine.rs:4417`).

#### 3.2 Reset placement (pass 1 S3)

The reset lives only inside the two discard bodies. `ShapingMemo::discard_lookup_index` (`font.rs:625`) sets `lookup_index = None` and `scan_visits_since_drop = 0`. `Engine::discard_paragraph_lookup_index` (`engine.rs:7189`) sets `paragraph_lookup_index = None` and `paragraph_scan_visits_since_drop = 0`. Every production drop reaches one of these bodies. In `font.rs` that is `clear` (614, also reached through the `clear()` calls of permission at 1516, source rebuild at 1758 and poison recovery at 3203), `insert` (692) and `retain_current_fonts` (2330). In `engine.rs` it is permission 4517, layout start 4807, reference retry 4868, note retry 4906, layout tail 4942, restart replacement 6578, paragraph publish 7285 and stage 7344, table publish 7378 and stage 7405, part publish 7443 and stage 7479. No call site gets its own reset.

#### 3.3 Gate placement

The gate sits only at the two production lookup callers, not inside `prepare_*`, so the L2 and L5 setups that call `prepare_lookup_index` and `prepare_paragraph_lookup_index` directly (`font.rs:5037`, `engine.rs:19011`, `engine.rs:19073` and the other direct calls in subcases 3 to 5) keep building as before. `prepare_*` themselves are unchanged, including their `is_some` early return, admission checks, fallible reserve and sort.

- Shaping, replacing the unconditional `memo.prepare_lookup_index()` at `font.rs:3208`: if `memo.entries.len() > SHAPING_INDEX_PROBE_LEN && memo.scan_visits_since_drop >= index_build_budget(memo.entries.len())`, call `memo.prepare_lookup_index()`.
- Paragraph, replacing `if reads { self.prepare_paragraph_lookup_index(); }` at `engine.rs:6871` to 6873: if `reads` and `self.paragraph_cache.len() > PARAGRAPH_INDEX_PROBE_LEN && self.paragraph_scan_visits_since_drop >= index_build_budget(self.paragraph_cache.len())`, call `self.prepare_paragraph_lookup_index()`.

#### 3.4 Lookup routes

The scan route is unchanged in order and predicates and runs whenever the index is `None` or `Some(empty)`. Afterwards it adds its actual visit count with `saturating_add`. For shaping that is the newest-first position of the success plus one, or n on a miss (`font.rs:3241` to 3262). For paragraphs it is the oldest-first ordinal of the success plus one, or n on a miss (`engine.rs:6897` to 6901). With `reads` false nothing is looked up or counted (`engine.rs:6902`).

The index route runs when the index is `Some` and nonempty. In production that implies `n > L`, because only the gate builds and any queue change drops.

1. Probe. Visit the first `min(L, n)` entries in the old order with the old predicate and the old trace hook: shaping ordinals `n - 1` down to `n - 24`, paragraph ordinals `0` to `25` through `candidate_matches`. A success there is the result. The route is total for any n: L2 and L5 setups that build directly through `prepare_*` at small n (`font.rs:5037` at n = 1, `engine.rs:19011` and 19073 at n = 13) probe the whole queue, and the window bounds below then select an empty bucket.
2. Search, only after a probe miss. Exactly two `partition_point` calls, with the probe window excluded by the ordinal bound. Shaping: `first = partition_point(|(c, _)| *c < fp)`, `last = partition_point(|&(c, o)| (c, o) < (fp, n.saturating_sub(24)))`, then visit `index[first..last]` in reverse (`font.rs:3211` to 3240). Paragraph: `first = partition_point(|&(c, o)| (c, o) < (fp, 26))`, `last = partition_point(|(c, _)| *c <= fp)`, then visit forward (`engine.rs:6882` to 6895).

The probe counts nothing toward the budget. The field comment at `engine.rs:3083` ("None is unprepared") changes to "None is not built in this phase". `font.rs:591` already reads "an empty declined index" and stays. The lookup comment at `engine.rs:6874` to 6875 changes to: "The index is only a collision filter. An old-order probe of the oldest 26 entries runs first, then only same-fingerprint ordinals beyond it, in the same forward order. A missing or declined index keeps the scan."

#### 3.5 Declined state (pass 1 S2)

A gate pass calls `prepare_*` at most once per phase that still holds `None`. If admission or reserve fails, `prepare_*` stores `Some(empty)` exactly as today and the phase keeps the scan route until the next drop. `prepare_*` is reached again on later lookups but returns at its `is_some` check, so no second reservation is attempted. The count keeps growing in the declined state, unused, and the next drop resets it with the index. Only `None` is eligible for a build.

#### 3.6 Transfer

`take_if_compatible` moves the whole Engine, so index, queue and `paragraph_scan_visits_since_drop` travel together unchanged, and a refused transfer leaves the donor's three values unchanged. The receiver's next layout drops and resets at layout start (`engine.rs:4807`), so no count crosses into a receiver lookup.

#### 3.7 Unchanged

Payload queues, entry-byte formulas, payload admission and FIFO eviction, the 2,048 entry and 16 MiB, 4,096 entry and 50 MiB, and 5,216 entry and 64 MiB limits, the index charge (actual capacity only from unused tier and aggregate space), every drop site, poison recovery through `clear`, Eq before every later context predicate, newest shaping and oldest paragraph selection, and the no-stale-repair rule are all unchanged. The new fields are fixed owner bytes, 8 bytes each in `ShapingMemo` and `Engine`, like the existing optional slot. They are not charged against payload headroom, and F286's census sees them through the owners' sizes. No repo test asserts either owner size.

### 4. Bound

#### 4.1 Work units

Per lookup, new work is the sum of:

- trace visits (scan, probe and bucket entries, each one fingerprint comparison plus whatever Eq and context predicates the old route also runs there),
- build rows,
- actual sort closure calls,
- actual calls of both `partition_point` predicates.

Old work `o` is the old route's visit count for the same lookup on the same queue. Payload admission is unchanged, so both routes see identical queues. Per-lookup bookkeeping (the count update, the gate arithmetic and the admission checks of a declined build) is O(1), like the fingerprint hashing both routes already do, and is excluded from both sides.

#### 4.2 Lemma 1, build ceiling

For `n >= 21` and `f = floor(log2 n)`, the rows plus actual comparisons of one build are at most `W(n) = 2n - 1 + ceil(43 * f * n / 8)`. For `f >= 4` this is at most `B(n)`, because `6n(f + 1) = 6nf + 6n >= 2n + 5.375nf`. Proof against the pinned 1.97.1 sources, for `T = (u64, usize)` with distinct rows:

- `sort_unstable_by` makes one closure call per `is_less` (`slice/mod.rs:3189` to 3193).
- For `len > 20`, `unstable/mod.rs:49` and 114 run `ipnsort`. `find_existing_run` makes at most `n - 1` calls (`shared/mod.rs:20`). Then `quicksort` runs with `limit = 2 * ilog2(n | 1) = 2f` (`unstable/mod.rs:136`).
- A quicksort node of length `m > 32` makes `m - 1` partition calls (`partition_lomuto_branchless_cyclic`, one call per non-pivot element, `quicksort.rs:249` to 281), at most 1 ancestor call (`quicksort.rs:51`) and pivot calls `p(m)`. `p(m)` is at most 3 below 64 (`median3`, `pivot.rs:79`). Through `median3_rec` (`pivot.rs:55` to 65) it is 12 for 64 to 511, 39 for 512 to 4,095 and 120 for 4,096 to 32,767. So a node costs at most `m + p(m) <= (19/16) m`, the worst case being `m = 64`.
- Nodes at the same depth are disjoint and there are at most `2f` depths (`quicksort.rs:37` to 42), so all partitioning costs at most `(19/8) f n`.
- Leaves are disjoint. A leaf of length up to 32 runs `small_sort_general`, since `size_of::<T>() = 16` exceeds the 8-byte network test and `16 * 48 <= 4096` (`smallsort.rs:180`, 197, 220, 241). Its count is two `sort8_stable` of 18 calls each, inserts of at most i calls into a prefix of i, and a merge of at most m calls, which is at most `8m`, with the maximum 252 at `m = 32`. A heapsort leaf of length `m > 32` makes `m + m/2` sift-downs of at most `2 * floor(log2 m)` calls each (`heapsort.rs:16`, 37 to 68), so at most `3mf`. Leaves therefore cost at most `max(8, 3f) n = 3fn`.
- Sum: `n + (n - 1) + (19/8) f n + 3 f n = W(n)`.

Check, part A: across every n from 2 to 4,096, three hashed random orders, sorted, reversed, organ pipe, sawtooth and McIlroy's adaptive adversary never exceed `W(n)`. The largest measured `(rows + sort) / B(n)` above 24 rows is 0.228. Toolchain 1.93.0 gives byte-identical counts.

#### 4.3 Lemma 2, search cost

`partition_point` calls `binary_search_by`, whose loop runs while `size > 1` with `size -= size / 2`, then makes one final call (`slice/mod.rs:2971` to 3016, 4855 to 4859). One call on a slice of length n therefore makes exactly `ceil_log2(n) + 1` predicate calls, independent of the data. Two calls make `P(n)`. Check, part B, verifies this for every n from 1 to 4,096 and every probed key. `P(n) <= P(2048) = 24` for shaping and `P(n) <= P(4096) = 26` for paragraphs.

#### 4.4 Lemma 3, one indexed lookup

If the probe finds the success, the new work equals `o`, because the probe is the old route's first `o` visits. Otherwise the success lies beyond the first `L` entries in old order, or does not exist, so `o >= L + 1`. The bucket visits beyond the window are entries the old route also visits after its first `L`, in the same order, up to the same first success. So the bucket count `b` satisfies `b <= o - L`, and the new work `L + P(n) + b <= o + P(n) <= o + L <= 2o - 1`.

#### 4.5 Theorem, factor 2

In every phase of either memo, on every stream, with the pinned toolchain's sort, the new work is at most twice the old work of the same lookups. Summed over phases, the same holds for the whole stream. Output and selection never depend on the toolchain. Only this work ceiling does, through Lemma 1.

Requalification. Lemma 1 is proved for the std sort of the toolchain pinned in `rust-toolchain.toml` (1.97.1). Whenever `rust-toolchain.toml` changes, the owner of that change requalifies Lemma 1 before the work ceiling is claimed for the new toolchain: fetch the new tag's seven sort and slice sources, diff them against `amd3-check/std-1.97.1-sort/`, redo the Lemma 1 steps for any changed comparison site, and rerun the check's parts A and B under the new rustc. A lemma that no longer holds needs a new `B(n)` through this plan before it ships. The legs' `n - 1 <= sort <= W(n) - n` interval remains a tripwire at the leg sizes, not a requalification. Builds with other toolchains down to MSRV 1.93 keep exact output. Their work ceiling is only measured (identical counts for 1.93.0 on every tested input), not proved.

Proof. If the phase never builds, every lookup is the old scan, so new equals old. If the build is declined, no rows are read and every lookup scans, so new equals old. If the gate builds at lookup j, the scans before j cost `V = o_1 + ... + o_{j-1} >= B(n) >= W(n)`. The gate requires `n > L >= 24`, so Lemma 1 applies with `f >= 4`. Lookups from j on cost at most `2 o_i` by Lemma 3. Total `<= V + W(n) + 2 * (o_j + ...) <= 2 * (old work of the phase)`.

Tightness and reduction, from the check:

- The factor approaches 2 only on streams that keep hitting depth `L + 1` after a build. The depth-25 hammer at n = 2,048 reaches 1.9135 per phase, with limit `1 + P / (L + 1) = 49 / 25`.
- The microscope's HLD 08 stream builds nothing and does exactly the old work, as do the CLAUDE.md stream and the D1 cycles.
- The fuzz runs (360,615 shaping lookups and 72,691 paragraph lookups, with forced collisions) give a worst phase of 1.22.
- A warm relayout of 256 paragraphs costs 32,896 old visits. The new work is at most 29,430 even with the sort at its Lemma 1 ceiling, so the reduction is proved from source. The model, with its own fingerprints, measures 20,135. At 1,024 paragraphs the ratio is 0.214 and at 4,096 it is 0.066.
- After a shaping build at n = 65, 100 lookups of the oldest text cost 4,200 against 6,500.
- The reviewed eager route reduces warm relayouts further (50.7 times at 4,096), but it multiplies miss-dominated work by 6 to 12. Design (a) gives up part of the best case to bound every stream.

### 5. Exactness

On every lookup, the probe followed by the windowed bucket evaluates the same-fingerprint candidates in exactly the old order, up to the same first success. The window bound excludes probed ordinals, so no Eq or context predicate runs twice. Check parts C, D and F assert identical choice and identical `(ordinal, stage)` Eq sequences against the old route on every lookup of every stream, including forced collisions, Eq refusals and context refusals. Poison recovery still calls `clear`, which drops and resets. Builds read only the current queue, and every queue change drops, so no stale index is repaired or consulted. Output and the hash harness are unchanged.

### 6. Plan supersession

| Plan line | Current text | Replacement |
|---|---|---|
| 61 | "None means unprepared, while Some(empty) can record declined index admission." | None means no index in this phase, below the gate or before the first build. Some(empty) records a declined admission, attempted at most once per phase. |
| 105 | "Real visit reduction and no authority loss" | With the pinned toolchain's sort, work, counted as visits plus build rows plus actual sort comparisons plus both `partition_point` calls, is at most twice the old scan visits in every drop phase of every stream. Lemma 1 is requalified whenever `rust-toolchain.toml` changes. Strict reduction on the named lookup-heavy legs (L2 S1 step 9, L5 P-reduce). Exactly the old work on miss-dominated legs (L2 S4, L5 P-miss). No authority loss. |
| 379 | "None is unprepared, Some(empty) is optional refusal/empty, nonempty is complete." | As line 61. |
| 384 to 388 | Charges, limits and the drop rule | Unchanged. Add: each discard function also resets its memo's scan visit count. |
| 389 to 390 | "carries unchanged index/queue together. No stale-index repair after partial Eq is allowed." | Carries the unchanged index, queue and scan visit count together. The receiver's layout start drops and resets. No stale-index repair after partial Eq is allowed. |
| 461, via REPORT:42 | "None is unprepared" | As line 61. |
| 461, via REPORT:44 | "On lookup build from current immutable queue ... Two `partition_point` searches find matching fingerprints." | On a lookup whose gate holds (rows above the probe length, and scan visits since the last drop at least `B(n)`), build from the current immutable queue. After an old-order probe of 24 or 26 entries, two `partition_point` searches bound the same-fingerprint rows beyond the probe window. |
| 461, via REPORT:52 | "build has n pair visits plus actual sort comparisons, binary range search has its actual logarithmic comparisons" | Add the probe visits and the scan visits that fund a build. The work ceiling of section 4.5 replaces any per-lookup speed claim. |
| 493 to 494 | "BEFORE actual build/sort/search counts" | BEFORE actual scan, probe and bucket visit counts, the build points, the build, sort and search counts and the work ceilings. |
| 508 | "not an invented observed-max threshold" | Kept. `B(n)`, `L` and `P(n)` are source-derived (section 4). The check's measured maxima are evidence only. |

Lines 104, 109 (test gate), 380 to 382, 455 to 457 and the twelve-name roster at 459 to 477 are unchanged. All new legs are subcases of the two existing names, with no new test, file, binary or export.

### 7. Changed passing assertions and invalidated evidence (pass 1 D4)

Under the rule, the reviewed L2 fixture (64 rows, budget 2,688) and the L5 fixtures (12 and 19 rows, below the 26-row gate) never build.

**L2, `font.rs` ede2c8fc.**

| Line | Was | Becomes |
|---|---|---|
| 4860 to 4863 | counters reset after an unasserted 64-miss prelude | first assert the prelude: rows 0, sort 0, search 0, `scan_visits_since_drop == 0` |
| 4869 | build rows `64` | `0` |
| 4870 | sort `> 0` | `== 0` |
| 4871 | search `> 0` | `== 0` |
| 4874 to 4882 | unwrap index, length 64, capacity charge | `lookup_index.is_none()`, `scan_visits_since_drop == 64`, trace length 64 |
| 4897 to 4901 | build rows `64` | `0` |
| 4903 | search `> first_search` | search `== 0`, count `128` |
| 4930 | `unwrap().is_empty()` | `is_none()` |
| 4932 to 4936 | reserve errors `1` | `0`. Below the budget no reservation is attempted. Caller decline moves to S1 step 10 |
| 4960 to 4979 | alias keeps the unwrapped index pointer | index stays `None` and the count is unchanged. The pointer check moves to S1 step 7b |
| 5064 | `lookup_index.is_some()` | `is_none()` and `scan_visits_since_drop == 1` |
| 5111 to 5115 | `repeated_visits == 3` | `== 64`. The indexed Eq trace moves to S1 step 7 |

Lines 4883 to 4889 (Eq ordinals 39, 17, 0), 4915 to 4929, 4938 to 4957 and 4980 to 5059 still pass. Line 4902 still passes but now compares 0 with 0.

**L5, `engine.rs` ed560171.**

| Line | Was | Becomes |
|---|---|---|
| 18895 | trace `12` | `78` (1 + 2 + ... + 12) |
| 18896 | built `12` | `0` |
| 18897 | sorted `>= 11` | `== 0` |
| 18898 | `0 < searched <= 120` | `== 0` |
| 18974 to 18978 | no fingerprint-miss visit | exactly 88 stage-0 visits, the old scan below the gate |
| 18979 | trace `18` | `106` |
| 18982 | build rows `38` | `0` |

Comments 18892 to 18893, 18973 and 18980 to 18981 change with them. Lines 18886 to 18891 and 18950 to 18971 (oldest successes, the Eq and context row order and counts (23, 13)) still pass unchanged. Lines 19086 to 19097 still pass but no longer reach `prepare` (14 rows). They become a below-gate control, and caller decline moves to P-decline.

**Invalidated evidence.** Slice E RED run 006 (`E-RED-overlay.diff`, "fingerprint-miss visits 88") no longer discriminates. The amended GREEN asserts those same 88 visits, so the old-scan overlay would pass subcase 2. Its replacement discriminator is P-chain doc B: segment Z must be 34 entries with 25 stage-0, plus 71 build rows, where the overlay gives 70 entries and 0 rows. Also invalidated:

- slice E GREEN runs 008 and 010 and mutant M1 run 011,
- the runs whose `--exact` argv in `s961-f300-claude-impl-1/RUNS.json` names L2 or L5, for that name only: 000, 033 and 065 (`oxml-layout`, L2), 008 and 010 (slice E GREENs, L5), 011 (slice E mutant M1, L5), 024 (R2-green-2, L5), 034, 066 and 074 (`rdocx-layout` LOCAL12, L5), and 052 and 058 (P1 GREENs, L5). The Native LOCAL12 runs 035, 067 and 075 never ran L2 or L5 and stay applicable,
- the L2 and L5 outcomes inside the package suite runs 001, 038, 039 and 069 (`oxml-layout`, L2) and 042 (`rdocx-layout`, L5), for those two names only.

Every other name's observations, including the other names in the P1 remediation runs 051 to 077, the hash manifests and microscope D1's measurement remain applicable. The LOCAL12 gate reruns on the amended source as for any source change.

### 8. New legs

All legs are subcases inside `font::tests::fx300_shaping_index_preserves_candidate_order_and_payload_bounds` (L2) or `engine::tests::fx300_paragraph_index_preserves_eq_order_and_lifecycle` (L5). Counters and traces are zeroed before the first step of each leg, and every step is asserted, so no prelude goes unasserted.

Each work control asserts `trace + build_rows + sort + search <= 2 * old`. Here `old` is the exact old visit count given below, which the test computes by an independent reference scan of the current queue (shaping) or by the stated closed form (paragraphs). There is no free constant. Sort counts depend on real fingerprints, so each sort is asserted only as `n - 1 <= sort <= W(n) - n`. Kills are the check's kill matrix (part F), where every listed mutant differs on at least one asserted observable.

**Shaping.** Carlito regular 11 pt, texts `t_i = "fx300 budget {i}"`.

- **S1** (one manager):
  1. Shape t0 to t63, 64 misses. Trace total 2,016, rows 0, count 0.
  2. Assert the 64 real fingerprints are distinct. Then discard, and forge `entries[50].3` and `entries[17].3` to t0's fingerprint.
  3. 41 times t0 (each trace 64, with Eq rows 50, 17, 0), then 63 times t63 (each `[(63, true)]`). Count 2,687, which is `B(64) - 1`.
  4. Miss t64. Trace 64, rows 0, insert, n = 65, count 0, index `None`.
  5. Twice t0, traces 65 and 65, rows 0, count 130.
  6. 40 times t0, rows 0, count 2,730, which is `B(65)`.
  7. t0 builds: rows 65, sort within [64, 2,161], search 16, trace 26 = ordinals 64 down to 41 with `(50, true)` the only true one among them, then `(17, true)`, `(0, true)`.
  - 7b. `set_caller_aliases` leaves the index pointer, the count and the memo counts unchanged.
  8. t64 gives `[(64, true)]` with search unchanged. t41 (depth 24) gives trace 24 ending `(41, true)` with search unchanged. t40 (depth 25) gives trace 25 with search +16. Work control for steps 3 to 8: old 5,596, new `5,557 + 65 + 32 + sort <= 11,192`.
  9. 100 times t0, each trace 26 and search 16. New 4,200 must be strictly below old 6,500.
  10. Miss t65 (n = 66, count 0). 42 times t0 gives count 2,772 = `B(66)`. Set `FX300_FAIL_INDEX_RESERVE` and zero the errors. t0 makes reserve errors 1, index `Some(empty)`, trace 66, rows 0. Twice more t0, errors still 1, traces 66. Clear the flag. Miss t66 makes the index `None` and the count 0.

  Kills: eager, `T(n)`, threshold `B - 1` (builds at step 4), `>` and its equivalent `>= B + 1` (no build at step 7), budget of `n + 1` or `n - 1`, `6n * ilog2(n)`, probe 23 or 25, no probe, no window bound (50 visited twice), reversed bucket, missing insert reset (stale 2,751 builds at step 5), missing body reset, decline retry (errors 3).
- **S2** (fresh manager). Fill t0 to t99. 41 times t0 plus 99 times t99 gives count 4,199. Miss t100 (trace 100, rows 0, n = 101). 42 times t0 gives 4,242 = `B(101)`. t0 then builds rows 101 with search 16 and trace 25. t100 gives trace 1. t77 gives trace 24 with search 0. t76 gives trace 25 with search 16. Both sizes are not powers of two, so the leg separates `P(n)` from pass 1's `2 * ceil(log2(n + 1))`. Same kills as S1 except window, bucket order and decline.
- **S3** (gate, fresh manager). Fill t0 to t23. 31 times t0 gives rows 0 and count 744, at least `B(24) = 720`. Miss t24 (n = 25). 30 times t0 gives count 750 = `B(25)`. t0 then builds rows 25 with search 12 and trace 25. Kills gate `n >= L` (builds at n = 24), `>`, `n + 1`, `n - 1`, `ilog2`, probe lengths and no probe.
- **S4** (D1 stream, fresh manager). Fill t0 to t2047 (trace 2,096,128). Then 8 cycles, each 13 times the newest text then one new text. Trace 16,488 = 8 × (13 + 2,048), rows 0, search 0, count 0 after each insert. Kills eager, `T(n)` (8 builds), missing insert reset and missing body reset.
- **White-box resets.** Seed the count from real scans, or set it to 7 where no lookup can precede the site, then assert 0 after each site: `ShapingMemo::discard_lookup_index` and `clear` on a standalone memo, `insert` (S1 step 4), permission (reviewed 4980, count 1 before), source rebuild (4988, count 1 before), `retain_current_fonts` (5070, count 1 before). Poison recovery (3203) calls `clear`, and the miss that follows inserts, so a missing reset there is an equivalent mutant. The body reset covers it.

**Paragraph.** Fixtures built like `fx300_paragraph_input`. A test-only helper `fx300_paragraph_sequence(&[usize])` builds a body from paragraph indices. A test-only counter `FX300_PARAGRAPH_INDEX_RESERVE_ERRORS`, incremented at the reserve failure in `prepare_paragraph_lookup_index` (`engine.rs:7262`), mirrors the shaping counter. Each leg first asserts its precondition: the hit and build deltas of `paragraph_cache_counts` equal the stated lookups, which proves one lookup per body paragraph. The trace splits into per-lookup segments at ordinal 0.

- **P-sub1 and P-sub2.** The rewritten subcases 1 and 2 of section 7, with count 0 after each layout.
- **P-chain** (engine `chain`). Cold layout of 64 paragraphs, D0 to D63, with distinct fingerprints asserted. White-box setup:
  - `cache[10]` and `cache[30]` get `fp(D40)`.
  - `cache[40].key.content_width_bits ^= 1`, with diagnostic "fx300 width".
  - Publish the five context duplicates of D40 from reviewed 18907 to 18917 ("fx300 context k"), then "fx300 first" and "fx300 second".
  - Now n = 71 and `B(71) = 2,982`.

  Doc A has 95 paragraphs: D0 to D63 without D10 and D30, then 14 times D63, 18 times D0, then D40. Expect:
  - hits 95,
  - trace 3,051 with 2,940 stage-0,
  - rows 0 and search 0,
  - the last segment of 70 entries with nonzero rows `(10,1) (30,1) (40,2) (64..68,2) (69,3)`,
  - count 0 after the layout,
  - "fx300 first" twice, and no "second", "width" or "context k".

  Doc B has 99 paragraphs: the same prefix with 19 times D0, then D40, D25, D26, D0. The count before D40 is 2,982. Expect:
  - rows 71, sort within [70, 2,360] (`W(71) - 71`), search 32,
  - trace 3,070 with 2,955 stage-0,
  - segment D40 = ordinals 0 to 25 (only `(10,1)` nonzero), then `(30,1) (40,2) (64..68,2) (69,3)`, 34 entries,
  - D25 = 26 entries ending `(25,3)` with no search,
  - D26 = 26 stage-0 entries then `(26,3)` with search +16,
  - D0 = `[(0,3)]`,
  - work control old 3,106, so `3,070 + 71 + 32 + sort <= 6,212`.

  Kills: `B - 1` (doc A builds), `>`, `n ± 1`, `ilog2`, probe 25 or 27, no probe, no window bound (`(10,1)` twice), reversed bucket ("fx300 second" chosen), eager, `T(n)`. Its "count 0 after the layout" assertions stay as lifecycle checks but kill no tail mutant, because the 6578 discard always runs after the last lookup of a successful layout.
- **P-decline.** Doc B again with `FX300_PARAGRAPH_INDEX_FAIL_RESERVE` set for the layout. Rows 0, search 0, trace 3,106 = old with 2,991 stage-0, reserve errors 1, identical pages. Kills decline retry and `B - 1`.
- **P-start.** On `chain` (n = 71), set the count to 2,981 by white-box, then lay out D0 to D9. Rows 0, trace 55. A missing layout-start reset builds at the second lookup.
- **P-miss** (engine `missy`). Cold 128, then warm 64 times (9 times D0 followed by a new "fx300 changed k"), 640 paragraphs. Hits 576, builds 64, trace 8,768 = 64 × (9 + 128) with 8,192 stage-0, rows 0, search 0. Kills eager and `T(n)` (64 builds), and a missing stage reset (the stale count crosses `B(128) = 6,144` in phase 45).
- **P-gate.** Cold 26 then warm D0 to D25 plus 18 times D25: rows 0, trace 819. Cold 27 then warm D0 to D26 plus 17 times D26: rows 27, search 12, trace 837, last segment 26 stage-0 then `(26,3)`. Kills gate `n >= L`, `>`, `n ± 1` and the probe variants.
- **P-err** (engine `broken`, error path). The engine, the valid family and the corrupted font bytes are built exactly as the reviewed fixture at `engine.rs:28364` to 28385 builds them. The `units_per_em` of a bundled face is zeroed in `head`, and the result is registered in `input.fonts` as family `invalid_family`. The same `input.fonts` is used for both layouts, so the font context does not change and warm reads stay on. Cold layout of D0 to D63, whose runs use `valid_family`. Assert it succeeds with 64 retained rows. Warm layout of D0 to D63, then 10 times D63, then one new paragraph F whose run uses `invalid_family`, 75 lookups. Expect:
  - `layout` returns `Err`, the hit delta is 74 with build delta 0, and F's own build assertions below hold (its 26-entry probe segment, rows 64 and search 14). Together these are the precondition that the lookups ran and the failure followed F's lookup, since the counts alone cannot tell a failure just before F's lookup from one after it,
  - before F the count reaches 2,720, at least `B(64) = 2,688`, so F builds rows 64, makes search 14 and has a trace segment of 26 stage-0 entries (probe only, empty bucket), sort within [63, 2,127],
  - trace 2,746 with 2,672 stage-0, old 2,784, work control `2,746 + 64 + 14 + sort <= 5,568`,
  - after the failed layout, white-box: `paragraph_lookup_index` is `None` and `paragraph_scan_visits_since_drop` is 0, with 64 retained rows,
  - a following warm layout of D0 to D63 succeeds with trace 2,080 and rows 0.

  F's failure returns `Err` through `layout_body_paragraph(...)?` (`engine.rs:5136` to 5148) out of `layout_transaction` before restart replacement at 6578, so the tail discard at 4942 is the only drop after those lookups. Kills a missing tail reset (count 2,720 after the error) and a deleted 4942 discard call (index of 64 rows and count 2,720 after the error), plus eager, `T(n)`, `n ± 1`, `ilog2`, probe 25 or 27, no probe and a missing body reset.
- **P-reduce.** Cold 256, then the same doc warm. Rows 256, search 1,620, trace 16,291 with 16,035 stage-0. Segments 1 to 166 are full scans of length 1 to 166, and segments 167 to 256 have 27 entries each. Assert `16,291 + 256 + 1,620 + sort < 32,896`, true for any sort up to `W(256) - 256 = 11,263`.
- **White-box resets in subcase 3.** Before each of the six seams and the permission change, set the count to 1, and assert 0 after: 7285, 7344, 7378, 7405, 7443, 7479 and 4517. Transfer: set it to 5, a refused transfer leaves the donor at 5, and an accepted transfer keeps 5. Add a unit leg that sets 7 and calls `discard_paragraph_lookup_index`.
- **Equivalent sites.** Reference retry 4868, note retry 4906 and restart replacement 6578 are not separately killable. `layout_transaction` has no early `return Ok`, and 6578 follows its last lookup and its last `?` reachable on success (6554). No paragraph lookup runs between 6578 and 4868 or 4942. Reads are off whenever 4906 runs (`engine.rs:4832` to 4833). So deleting one of these discard calls, or only its reset, changes no observable. The model now contains the 6578 drop, and its mutants for a missing 6578 reset and a deleted 6578 call survive every leg, as expected. Layout tail 4942 is equivalent to 6578 on every successful layout for the same reason. It is distinguishable only on an error after lookups and before 6578, which P-err provides. The body reset and the microscope's check that these sites still call the discard function cover the rest.

### 9. HLD edits (pass 1 D7)

The plan's HLD impact list already names 03, 08 and 12, and no file is added.

- **HLD 03**, "The shaping memo and the Word engine's retained paragraph cache ..." (reviewed lines 277 to 282, live anchor line 278). Replace the last sentence, "A declined index keeps the old scan.", with: "The same drop resets a count of old-scan visits. A lookup builds the index only when the queue holds more than the probe length, 24 shaping rows or 26 paragraph rows, and that count has reached `6 * n * (ilog2(n) + 1)` for n rows, a ceiling on the build's rows and sort comparisons proved for the pinned toolchain's standard library sort and requalified when that toolchain changes. Until then, and after a declined admission, which is tried once per drop, lookups use the old scan."
- **HLD 08**, "Cache candidate order, offsets and restart authority" (reviewed lines 1684 to 1688). After "A collision grants only a candidate.", add: "An indexed lookup first visits the newest 24 shaping entries or the oldest 26 paragraph entries in the old order, then only same-fingerprint candidates beyond that window, so every equality and context check runs on the same entries in the same order as the old scan, and output is unchanged."
- **HLD 12**, F-X300 controls paragraph (reviewed lines 1890 to 1894, live 1891 to 1895):
  - Replace "and requires the old trace order, the oldest success and no fingerprint-miss visit." with "and requires the old trace order and the oldest success. Below the build gate it requires the exact old scan, including every fingerprint-miss visit."
  - After "at permission change,", insert "resets the visit count with it,".
  - Before "The restart-owner control", add: "The build controls take each memo to one visit below its budget `6 * n * (ilog2(n) + 1)` and then exactly to it, at more than one row count. They require no build, then a build of n rows, a search of exactly `2 * (ceil(log2 n) + 1)` comparisons and a probe of 24 or 26 visits. An error-path control lays out a warm document whose last paragraph fails after its lookup has built the index, and requires the layout tail to drop the index and reset the visit count. Each work control requires visits plus build rows plus actual sort comparisons plus search comparisons to stay within twice the old scan visits on the same stream, and below them on the lookup-heavy streams. Miss-dominated streams build nothing and do exactly the old work."

### 10. Running worker (pass 1 S4)

Worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x300-claude`, branch `work/f-x300-claude`, sole writer claude after Q-S961-INT-27. It is dirty and active: `engine.rs` changed at 21:31 and 21:39 for the P1 restart remediation. Before it changes either lookup, either memo field or L2 or L5, it must record the `/implement-feature` step 1 revision acknowledgment (`.claude/WORKFLOW.md:92` to 96) in its existing progress record. That acknowledgment names:

- the adopted plan revision's identity,
- the superseded lines of section 6,
- the invalidated evidence of section 7,
- the statement that the P1 restart remediation evidence is unaffected.

No other worker is affected.

### 11. Hash harness and risk

Output is identical by section 5, so the hash harness is expected unchanged. The risk rows are unchanged. The performance row's work-bound control is now the section 8 work controls.

### 12. Closure of pass 1 findings

| ID | Closure |
|---|---|
| D1 | The gate funds a build with actual old-scan visits of at least `B(n)`, a proved ceiling on build rows plus actual sort calls (Lemma 1). Cheap pre-build hits can no longer pay for a build they did not fund. Factor 2 per phase (section 4.5). The D1 cycle stream builds nothing. |
| D2 | The search bound is the exact data-independent `2 * (ceil_log2(n) + 1)`, verified for every n up to 4,096. Legs use n = 25, 27, 65, 71, 101 and 256. |
| D3 | Exact build points: one visit below the budget at n = 64 and 100 and exactly at it at n = 65 and 101 (shaping), both at n = 71 (paragraph), plus gate boundaries 24 and 25, and 26 and 27. Per-site reset legs. Kill matrix in check part F, where every mutant listed in section 8 is killed by a leg whose observable a test asserts. Version 3 corrects the tail claims (section 14, D1). |
| D4 | Section 7 lists every changed assertion and the invalidated runs, and names P-chain doc B as the new E discriminator. |
| D5 | Section 6 covers 105 (not 104), 61, 379, 389 to 390, 461 via REPORT:42, 44 and 52, 493 to 494 and 508. |
| D6 | Section 4.1 defines both sides, with `old` computed exactly per lookup on the current n. No free constant. Section 8 states every bound. |
| D7 | HLD 03, 08 and 12 edits in section 9. |
| S1 | P-miss and P-reduce use a retained queue fixed within the layout and stage drops, with n the retained length only. |
| S2 | Section 3.5. |
| S3 | Sections 3.2 and 3.3. |
| S4 | Section 10. |
| N1 | Section 0 pins blobs, gives live offsets and pins the live hashes. |
| N2 | The fields are named `scan_visits_since_drop` and `paragraph_scan_visits_since_drop`. |

### 13. Unverified

- No repo build or test ran. Every leg value comes from the standalone model. It reproduces the microscope's production counts exactly, but its fingerprints are not production's, so the legs assert sort counts only by the Lemma 1 interval.
- The paragraph legs assume one paragraph-cache lookup per body paragraph for these flat fixtures, and that a warm body differing from the cold one keeps `matches_input_after_unchanged_fonts_ignoring_notes` true (`engine.rs:3370` to 3410 compares sections, not body). Each leg's precondition assertion checks the first assumption.
- Lemma 1 rests on reading the 1.97.1 sources and is not machine-proved. The check's adversarial runs found no counterexample, and toolchain 1.93.0 gives identical counts.
- The live worker files differ from the reviewed blobs, and the writer must map lines at implementation.
- P-err assumes that registering the corrupted face does not fail the cold layout, and that resolving it fails inside F's block layout after F's cache lookup. Reviewed `engine.rs:28386` to 28418 shows this order for a cold engine. P-err's precondition (`Err`, hit delta 74, build delta 0) checks it on the warm path. If the error surfaced earlier, the leg fails its precondition rather than passing silently.

### 14. Revision 3, closure of contract pass 2

| ID | Closure |
|---|---|
| D1 | The check's paragraph model now runs the 6578 restart drop at the end of every successful pass, in cold and warm layouts, after the last lookup. I chose option (a). A white-box error-path leg, P-err (section 8), uses the reviewed corrupted-font fixture (`engine.rs:28364` to 28418) on a warm engine. F's lookup builds the index and then `layout_body_paragraph(...)?` returns `Err` before 6578, so only 4942 runs, and the leg asserts index `None` and count 0 after the error. In the rerun kill matrix (`amd3-check/out-1.97.1-base08.txt`, part F), a missing tail reset and a deleted 4942 call are killed only by P-err. A missing 6578 reset and a deleted 6578 call survive every leg and are declared equivalent beside 4868 and 4906. The P-chain kill list no longer names the tail. The equivalent-site paragraph explains 4942. The D3 closure now limits the claim to asserted observables. Every other cell of the matrix is unchanged from version 2, and so is every other leg value. |
| S1 | Section 7 now lists exactly the passing runs whose `--exact` argv names L2 or L5: 000, 008, 010, 011, 024, 033, 034, 052, 058, 065, 066 and 074. It also lists the package suite runs 001, 038, 039, 042 and 069 for those two names. It removes the Native runs 035, 067 and 075, which stay applicable. |
| S2 | The line 105 replacement, the theorem and the HLD 03 sentence now say "pinned toolchain". Section 4.5 adds the requalification step whenever `rust-toolchain.toml` changes: diff the new sort sources, redo the changed Lemma 1 steps, rerun parts A and B, and revise `B(n)` through this plan if the lemma fails. For other toolchains down to MSRV 1.93, output stays exact and the work ceiling is measured only. |
| Nit 1 | Section 3.2 cites the `clear()` calls at `font.rs:1516` and 1758. |
| Nit 2 | Section 3.4 changes only the `engine.rs:3083` field comment, keeps `font.rs:591`, and gives exact replacement text for `engine.rs:6874` to 6875. |
| Nit 3 | The probe visits `min(L, n)` entries, and the route is total for small directly built indexes. |
| Nit 4 | Section 3.1 states the invariant that no lookup runs between a queue mutation and its preceding discard, including the tail mutations at `engine.rs:4955`, 4958 and 4996. |

The rerun check reports these results:

- **Parts A and B** are unchanged: Lemma 1 has no violation for any n from 2 to 4,096, the largest measured cost is 0.228 of `B(n)`, and the search cost is exact for every n.
- **Part C** is unchanged: the HLD 08 stream reproduces 32,576 lookups, 10,870 misses and 39,950,798 old visits, with version 3 equal to the old route.
- **Part D** is unchanged.
- **Part F** keeps every version 2 leg value and adds P-err: 75 lookups, old 2,784, trace 2,746, rows 64, search 14, count 2,720 at the error and 0 with index `None` after it.
- **Toolchains.** The 1.93.0 output equals the 1.97.1 output byte for byte.

### Unreachable approved LOCAL subcases, recorded at adoption

Two subcases of the approved L6 roster cannot be reached through any real input, as the writer reported after microscope pass 1 D5 (`s961-f300-claude-impl-1/RUNS.json`, scratch probe 056 and runs 055 and 057). A real writer failure inside a layout is unreachable because the single block writer serializes raw, control and field text verbatim and its only fallible gate, `admit_word_model`, already ran on the whole document in `prepared_semantic_layout_input`. A note failure after the writer is unreachable because the transaction runs `body_note_references` over every body paragraph before any restart admission, and extraction fails only through `RunContent::Field`, which is never plain. L6 keeps the synthetic `Unserializable` leg and a characterization leg for each, and the restart-site no-slack branch stays covered by its shared enforcement function at the six addition seams.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumer F-X306, under the run-sprint dependency-prefix route. It actually passed LOCAL12 12 of 12 with the amendment 2 legs and L6 to L8, RED before GREEN on every slice, every listed mutant RED, strict lint, format, prose and skills sync, and independent microscope passes 1 to 3 and composition pass 1 ending at 0 defects and 0 smells. The composed tree matched the tracked hash baseline with 49 entries and 7 golden pixel buffers. The provider source is integrated at `ec008c7b`, the squash of the reviewed worker head `71499d3c`, and the integrated tree compiles cleanly for oxml-layout, rdocx-layout, rdocx and rdocx-cli with all targets. The bundled font base, shaping and paragraph indexes and restart owner rows that F-X306 composes with are in that source. Every final sprint obligation stays pending, including the consolidated timing and RSS campaign and the final output and font union. No AS_BUILT or SPRINT_TRACKER entry is written here.

## INT note, F-X306 deterministic engine retention and L8, 2026-11-13

Recorded by the claude INT with the F-X306 composition clarification revision 4 (`~/rdocx-temp-custody-20261112/s961-f306-impl-1/CLARIFICATION-r4.md`), adopted in the same commit. No user decision changes, and no approved F-X300 rule, limit, charge or LOCAL provider checkpoint changes.

Row L8 of the approved LOCAL roster (line 475), `document::tests::fx300_native_projection_preserves_actual_plain_owners`, ends with a Weak-count pin on the four body owners. It was written while the Native deterministic miss built a fresh Engine on every call, so only the retained normal-font engine held restart owner rows across calls. F-X306 retains one deterministic Engine per `Document`. Its restart record binds the same production `Weak` to each plain owner through the unchanged owner-row path, so after the test's deterministic layout each plain owner holds one `Weak` from each retained engine.

- `bound_first`, read after one normal layout, stays `[1, 1, 0, 1]`.
- `bound_after_edit`, read after the warm normal layout and one deterministic layout, becomes `[2, 2, 0, 2]`. The nonplain paragraph still holds none, and the edited slot's new owner is bound by both engines after its writer ran.
- The pin at `crates/rdocx/src/document.rs:83837` to 83840 (claim Base 2107127b of F-X306) becomes `(vec![1, 1, 0, 1], vec![2, 2, 0, 2])`, and its comment names both retained engines. Every other assertion of L8 is unchanged.
- F-X306 carries the change in its own diff. A mutant that does not retain the deterministic engine restores `[1, 1, 0, 1]` and fails the new pin.

The F-X300 checkpoint evidence at 77e10d34 stays valid for its source. The new value is F-X306 evidence. The owner-row charge of the second retained engine is counted with the F-X306 DeterministicEngine endpoint in the F-X286 composed census.

Under F-X286 DeterministicEngine omission, and in NativeAll and PythonAll, the L8 second reading stays `[1,1,0,1]`, the expected absence value for section M.
