# F-X300, Reuse bundled fonts and index shaping and layout caches

**Status**: approved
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

- [ ] Pin dependency source and actual base/selected-face copy sites.
- [x] Select the exact queue/index representation and unused-headroom accounting below.
- [ ] Preserve all invalidators, key order and Field/private work.
- [ ] Close both scalar-offset consumers and SA property predicate.
- [ ] Close real restart authority or retain the unqualified pending substage.
- [ ] Obtain source-sensitive local proof and final unchanged output/font union.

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
