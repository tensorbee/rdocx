# F-X302, Prefilter and single-pass text replacement

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284

Root approved this finite design after the independent batch review, the direct-literal mechanism review, the allowance review and semantic contract closure. Frozen proposal inputs and SOURCE_PINS.json are retained under `.claude/scratch/S96.1-design-inputs/static-design-batch-b-1` at capture HEAD2c7b0057. Revalidate affected source against the eventual consumer Base, especially F-X285/F-X286 and F-X290 integration, before claim.

Q-S961-03 keeps all 26 stories in S96.1. This overrides F284's earlier capacity deferrals, not its source-fact caveats. Q-S961-04 retains the original four TOC sources and their missing proof. Q-S961-05 requires F286 repair before close, with no new carry. None approves a public API, profile, feature or output delta. Focused real work-count and functional diagnostics may coexist with other builds. Every qualifying elapsed/RSS observation runs once in the consolidated final campaign with authenticated ordinary artifacts, original cohorts/orders/thresholds and fresh host admission. No private size, counter or loaded-host observation is a timing pass.

## Problem

Current literal replacement admits then clones every nonempty-pattern paragraph in crates/rdocx-oxml/src/placeholder.rs:46-75. replace_matches_in at1028 rebuilds text and its character map after each match. Native replace_batch at document.rs:50624 applies ordered pairs to body/header/footer, flushes, then revisits raw text-bearing parts. The proposed all-pattern simultaneous algorithm is not equivalent: later pairs can match earlier output. F284's source facts confirm work, not its contribution to Cell.replace_text latency.

## Spec reference

- docs/hld/03-architecture.md, Shared Word document operations.
- docs/hld/04-opc-and-packaging.md, Producer read and writer authority.
- docs/hld/10-bindings-spec.md, Python Word document operations.
- docs/hld/12-testing-strategy.md, bounded work and actual build/artifact/semantic evidence.
- F284 opening review F302 disposition and the pinned static review section4.4, confidence limits retained.

## Approach

Keep exact pair order for ordered APIs. Native replace_all(HashMap) keeps its actual existing map iteration contract, with no new sorting or stable-order promise. Python replace_all consumes an iterable of 2-tuples or 3-tuples with optional expected counts and returns the existing tuple. Within ONE literal pair, perform actual paragraph admission and the existing accepted-run/wrapper walk before a borrowed no-hit decision. Only then avoid constructing a mutable paragraph candidate when the same readable text cannot contain the literal. Do not prefilter before admission, Field/raw/namespace checks or a previously observable failure.

Use a text-only projection over the successful accepted-run walk for the no-hit check. An admitted true miss with no wrappers avoids the paragraph candidate and character map. For positive matches, the direct-run proposal below resolves byte ranges with forward cursors and applies only eligible edits in left-to-right order through the existing single-run edit and installation. Preserve intermediate xml:space updates. On a crossing or unsupported match, replay the original whole loop before any candidate mutation. For pairs [('A','B'),('B','C')], A becomes C with both counts. For ('A','AA'), each original A is substituted once. Empty placeholder returns zero before admission. Unicode positions use UTF-8 byte ranges.

Regex zero-width and capture expansion retain the old loop until a separate exact semantic proof closes their next-match semantics. They are explicit unchanged routes, not silently claimed single-pass. Keep original body, referenced header/footer, raw paired-textbox and note visitation order. Stage only actual changed parts, but still run the existing mandatory staging/read/graph checks in the original order. A raw mirrored branch can change with count zero, so neither count nor text-only equality authorizes dropping that write. Whole operation remains staged and atomic. No new public API, cache, multi-pattern dependency or Source allowance.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Literal kernel | try_replace_in_paragraph(&mut CT_P, &str, &str) -> Result<usize> and existing single-run editor | Existing admission and accepted-run walk precede text-only check. Eligible hits keep forward edit order | Direct/split run, control/revision/field, candidate install |
| Native batch | try_replace_text -> Result<usize>, try_replace_all_expected -> Result<Result<Vec<usize>, ReplacementCountMismatch>> | Ordered pairs, exact per-pair counts, first refusal | Live original, candidate, failure, save/reopen |
| Public consumers | Python try_replace_text/replace_all at document.rs17132/17178, CLI commands::replace2240 | Actual arguments/defaults and Conservative publication unchanged | Held/fresh/native/CLI same input |
| Raw/notes | replace_in_xml_parts51102 and rewrite_note_parts | Qualified actual part and paired physical counterpart, including count-zero changes | Source bytes, changed part, actual reopen |
| Scoped consumers | Python Paragraph.replace_text(old,new,*,expect=None) and Cell.replace_text(old,new,*,expect=None), Native try_replace_text_at_owned/try_replace_text_in_cell_owned/story-cell variants | Existing scoped prepared kernels remain separate, no claimed Cell throughput repair | Direct/related/nested/held/refusal controls |
| Regex | replace_regex/replace_all_regex | Unchanged authoritative path | Zero-width, capture, Unicode, refusal control |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Existing Native API | No return, count, expected-count, error or panic-wrapper change. No match can still report a real earlier source error | Current document.rs49089-49112/49769/50624 | A302-1/3 |
| Ordered semantics | Later pair sees earlier result. A rejected wrapper crossing advances exactly as before. Replacement containing pattern terminates | placeholder.rs1028. document.rs49779 | A302-2 |
| Storage/source | Preserve first-run RPr, whitespace, raw attributes, wrapper order and every unchanged member | Existing source/Field kernel, not text-only proof | A302-3 |
| XML input/error | Invalid characters, private Field, malformed late raw part retain actual typed error and immediate-input atomicity | Existing checked Native methods and model admission | A302-4 |

## Dependency readiness

F-X284 is actually done at its integrated local provider checkpoint f04357ff, with the complete reviewed ranking and final rider debt preserved. Approval alone is not implementation readiness. Shared owners must acknowledge the final canonical contracts. F285/F286 memory/Source protocols and F291/F294 comparison ownership are not replaced. No new formal dependency is silently added by a shared file or final evidence requirement.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|
| A302-1 | 0/1/many hits, 25/100 and250/1000 unrelated paragraphs | Same success/count/output. Eligible misses avoid the old kernel candidate and one character map. Count text projection, positive planning and Native staging separately | Native/Python/CLI | fx302_literal_work_after_admission | F295 defined work budgets plus original F285 protocols |
| A302-2 | A->B then B->C, A->AA, Unicode cross-run, overlapping and rejected wrapper crossing | Exact old order/count/format ownership | Kernel and batch | fx302_ordered_pairs_and_original_occurrences | Installed public union |
| A302-3 | Nested header, body control, paired textbox and notes with opaque neighbors | Complete same package/model and scoped source attribution | All literal publishers | fx302_changed_parts_keep_raw_and_mirrored_copies | Applicable schema/archive union |
| A302-4 | Valid prefix then malformed/private late owner, count mismatch, invalid replacement | Exact first error and source/package/held/sentinel unchanged | Native/Python/CLI | fx302_nohit_does_not_skip_refusal | Full source/resource/ownership union |
| A302-6 | Same direct/related paragraph and nested cell source | Exact existing scoped counts, attribution, held/fresh and atomicity, with no claimed changed work | Python Paragraph/Cell and Native scoped methods | fx302_scoped_siblings_are_unchanged | Original F285 consumers remain independent |
| A302-5 | Regex zero-width/capture counterpart | Complete unchanged output/error | Regex existing paths | Existing regex_* plus same-state controls | Regression/hash union |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Ordered/cascading | Two pairs, replacement contains literal, same-pattern repeat | Exact independent old/fixed destinations and counts | Simultaneous Aho-Corasick semantics |
| No-hit invalid | No text hit but malformed late Field/raw | Same failure before allocation optimization | contains shortcut bypassing admission |
| Protected stretch | First run split Unicode, nested control/revision, raw attributes | Same first-run formatting and exact accepted ranges | Whole-paragraph text-only rewrite |
| Sticky whitespace | One parsed text item `" Xq Xz"` with preserve flag false, replace `" X"` with empty | Forward edits leave `"qz"` with flag false. Check the actual predecessor and written attribute | Reverse edits temporarily leave `" Xqz"` and set the sticky flag |
| Mirrored zero count | Only alternate physical copy needs change | Both copies coherent despite zero counted matches | Staging only count-positive parts |

## Rejected alternatives

- Simultaneous all-pair matching changes ordered semantics.
- Skipping admission on no hit changes first errors and resource behavior.
- Replacing raw parts from typed projections loses opaque source.
- General regex optimization is not needed for the closed literal mechanism.

## Test plan

**Test gate, verbatim**: regression plus F-X295 work budgets.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local | Regression/count | Existing placeholder.rs tests and Native integration_test.rs plus named fx302 controls | Genuine old repeated-map/clone work RED after semantic success, fixed GREEN |
| Local | Installed functional | Existing test_core.py and CLI integration.rs | Ordered results/count mismatch/held/fresh/refusal |
| Final | Consolidated | F295 work budgets, F285 full public originals, scoped-to-integrated source artifacts | No threshold or input substitution |
| Final | Risk | Existing XML/Field/schema/typing/archive/hash union | No new Word parity claim required by a neutral kernel |

Use existing test modules and integration entrypoints. No extra test binary, binary fixture, worker-wide suite or per-story external oracle campaign. Deterministic work controls count actual completed scans, copies, decodes or jobs, not constant function-entry tokens. A source compile failure is not semantic RED. Public success and full semantic checks precede the intended old-source work failure. Final measurements preserve each original ordinary baseline and full public boundary.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md

## Risk routing

Parser/serializer, bounded edit, cached source, shared consumers and bindings rows apply. Preserve capture/source ranges, schema order and actual late refusal. Final installed Native/Python/CLI equality, strict typing and WASM build remain earned. F295 literal budget definitions are reconciled by the selected work contract below, without a new formal dependency or numerical ceiling.

## Hash harness

All49 keys and7 pixel controls expected unchanged relative to the admitted integrated predecessor. F291/F290's already declared deltas remain separately attributed. No replacement optimization permits harness normalization.

## Implementation checklist

- [x] Root reconciled the selected source contract and answered design decisions. Final qualification remains pending.
- [x] Revalidate source pins, actual dependencies and shared file leases before claim.
- [x] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair.
- [x] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [x] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately.
- [x] Update exactly the HLD worklist, then obtain an actual independent microscope.
- [ ] Integrate applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

## Contract closure

No public operation is inferred from a similar name. Every changed producer is mapped below to its actual consumer and observable failure/positive controls. Unknown optional proof declines to the existing complete path. A prefix or cache hit never supplies missing Source, Field or resource authority. No method, budget or threshold is implicitly changed by this proposal. Old reported times, estimated memory multiples and stale target sizes remain external claims, not current evidence. Unresolved rows below block approval where marked.

## Open questions

None. The exact source mechanism, debug observer and source-derived allowances below are selected. Local implementation and scoped qualification are recorded below. Final integrated qualification remains due.

## Source constraints on the literal fast path

The prepared kernel is a semantic reference for selected edits. Calling it
once with many ranges still invokes `replace_matches_in` once per range at
`placeholder.rs:319`. Each successful invocation walks runs again, builds
one map for the edit and another for the terminal miss, then performs
cleanup. Optional run properties add more work. It also
validates prepared replacement characters and the resulting paragraph under
the prepared route's own contract. Keep the literal route's existing
admission and first-error boundary.

An original offset list is unsafe for the general typed paragraph route.
For example, take one accepted run containing two separate text items
`"a"` and `"ba"`, and replace `"ab"` with `"x"`. The current match
classifier groups by run, and the same-run editor applies both byte offsets
to the first text item at `placeholder.rs:1603`. This predicts text items
`"x"` and `"ba"` on the existing route. A conventional splice across the
two items would produce concatenated text `"xa"`. Freeze this distinction
with an actual predecessor control. Keep multi-item cases on the existing
literal loop until their exact behavior is established. This optimization
does not select a behavioral correction.

For the no-hit case, the old loop still calls `remove_emptied_runs_in` with
an empty list at `placeholder.rs:1108`. That function visits wrapper context
and removal paths, even when no wrapper is written back. An initial bounded
no-hit candidate should require an actual successful walk with no wrappers.
The remaining root cleanup iterates zero paths and scans an all-false mask
at `placeholder.rs:1956`, so it reaches no fallible removal. A rejected crossing or
an unreadable wrapper supplies no shortcut authority. Keep the old path for
the checked literal adapter that registers original Field inputs.
The true-miss predecessor builds one character map. Project text in
the exact `build_char_map` traversal order using the same readable
`RunContent::Text` items and skip rules. Measure completed text projections
and bytes separately from completed character maps and paragraph candidates.
Native operation staging and package flush have their own work.

For multiple hits, close the narrow direct-run case first. Require one text
item per participating run and keep the existing left-to-right edit order
and intermediate whitespace flag updates. A reusable original occurrence
list needs a proof that each accepted edit consumes exactly its matched
range and leaves the unsearched suffix intact. Cross-run removal, wrapper
write-back and raw mirrored updates retain their existing paths until
separately qualified. These paragraphs retain the original source constraints
that preceded selection of the mechanism below. Their then-pending predecessor,
mechanism, work and review obligations are reconciled in the local checkpoint.

Root adopts the reviewed direct-literal source mechanism from
`.claude/scratch/S96.1-design-inputs/f-x302/direct-literal-contract-closure-1`.
The independent review is
`../reviews/F-X302-direct-literal-contract-pass-1.md`. The selected mechanism
uses one original text buffer and two deterministic forward cursor passes.
It retains no heap span list, occurrence list or copied paths.

Run actual admission once. The optional branch is limited to ordinary typed
body replacement, with controls, revisions, raw wrappers, hyperlinks and
non-Text content excluded. A successful actual walk supplies the projection.
Only selected direct runs with one Text item, absent RPr and no raw or
alternate drawing payload qualify for the initial positive route. A crossing
or failed qualification declines before candidate mutation.

Factor the existing String splice into a private byte-range helper. The old
map editor keeps its old endpoint and content-item interpretation and calls
that same splice. The new branch supplies the qualified item-local UTF-8
range inside the existing edit_run clone and installation. Its preflight
checks current and projected lengths and offset translation. Replay uses the
same original stream and forward cursor. The immutable input borrow and
optional stream end before the staged candidate is published.

Let L be the exact readable byte count measured before growth. Request at
most L stream bytes through a fallible reservation and retain the optional
buffer only if its reported capacity is at most L. This bounds retained
stream capacity. Record rejected transient allocations separately. The
actual TextWalk path storage and fixed cursors count too. Drop all optional
buffers before a declined path runs the old clone and loop.

For H accepted hits, count H actual run clones and text rebuilds. If U_i is
the pre-edit run length, P the pattern length and R replacement length,
charge summed U_i clone bytes and summed U_i-P+R rebuild bytes. Keep those
counts separate from projection, actual retained capacity and outer staging.
Growing strings can still incur quadratic per-run rebuilding. Eligible
misses use one projection, no candidate and no character map. Eligible
positive calls use one projection, two cursor passes, one candidate and no
character map. Compare against the actual old H+1 maps.

Preserve the explicit legacy literal callable for the infallible wrapper,
header/footer, raw textbox, notes and no-context scoped block callers.
The checked scoped Field adapter, prepared templates and regex keep their
existing kernels. These exclusions require actual routing controls, since
raw and notes currently call the shared ordinary helper.

The reviewed mechanism closes the proposed byte editor and optional storage
schedule. F-X295 retains its separate whole-provider implementation and final
qualification obligations. F-X302 predecessor observations, reservation refusal,
compiled replay, routing and bounded installed public evidence are recorded in
the local checkpoint below.

## Selected literal work observer and local controls

Root adopts the two debug-only functions proposed in the independently
reviewed F295/F302 allowance packet. Their signatures are
`begin_literal_work_observation() -> bool` and
`end_literal_work_observation() -> Option<([u64; 42], [u64; 8], bool)>`.
Use one inactive fixed thread-local ledger in existing placeholder.rs.
Nested begin refuses without reset. End deactivates. Checked overflow or
unfinished work invalidates the record. The API measures actual named
admission, walk, map, projection, clone, splice and search sites. Preserve
the exact slot protocol in the retained reviewed packet. Native staging
metrics remain a separate observation.

The source allowances use actual returned run count N, original byte/scalar
lengths L/S and original accepted hit count H. An eligible miss has one
admission, one walk, one projection, one search, no candidate and no map.
A positive call has one candidate, H selected-run clones, H splices and
H+1 searches in each of the two passes. Combined cursor advances are at
most 2N. Count qualification, length measurement, copy and scalar-proof
visits at their actual loops. Sum cumulative run-clone and splice bytes
from each intermediate length. On decline, charge the completed optional
prefix plus the complete original legacy trace.

The finite controls live in existing placeholder and Native inline modules.
Their names and source recipes are in the reviewed allowance packet.
The actual old instrumented source must reach equal semantics before
failing the first map-zero assertion. A separate consumed extra real
character map must trigger that same assertion. Track public Native
ordinary calls with 25/100 and 250/1000 unrelated paragraphs, keeping
installed Python and CLI behavior as their existing separate functional
routes.

For deterministic reservation refusal, use an OOXML cfg(test)-only
thread-local transport at the actual optional reserve call. It substitutes
`usize::MAX` for that one request to a fresh byte Vec, producing an actual
TryReserveError capacity refusal without a large allocation. Restore the
test state on every exit. The ordinary branch still requests L. Assert
the actual declined branch and unchanged legacy output, count and first
error. Record the test request and its capacity-overflow reason separately
from ordinary request bounds. This exercises reserve-error recovery.
Allocator exhaustion remains an unobserved error kind whose identical
recovery branch is checked by source review. Never call an arithmetic-only
precheck an observed reservation error.

Root's design validation confirms the existing public signatures, literal
ordering and refusal boundaries, complete named caller routing, UTF-8 units,
forward whitespace behavior, concrete debug visibility, local old-source
and sensitivity controls, HLD worklist and final source/artifact obligations.
The reservation control uses the pinned Rust RawVec grow_exact and
layout-array capacity-overflow path. The selected control has actual local
code and observed error evidence in the checkpoint below.
[Pinned Rust reservation source](https://github.com/rust-lang/rust/blob/8bab26f4f68e0e26f0bb7960be334d5b520ea452/library/alloc/src/raw_vec/mod.rs#L725)

The independent literal and work-contract reviews report zero findings in
their respective scopes. The F-X295 literal definitions are reconciled in
both plans. The earlier pending and unclaimed statement described the design
checkpoint before implementation. F-X302 is now claimed and in-progress with
Owner codex. This preparation does not mark it done or complete a provider.


## Rejected optional stream allocation observation

The existing debug literal ledger additionally records three fixed u64 scalars:
completed successful allocations rejected for capacity greater than L, cumulative
actual request bytes for those allocations, and cumulative actual returned
capacity bytes for those allocations, in that order. These are cumulative event
and byte units, not retained bytes, allocator overhead, peak memory or RSS. The
actual returned capacity is recorded before the real buffer drops. A failed
TryReserveError reports no completed allocation. Ordinary stream requests remain
at most L and retained stream capacity remains at most L. The existing42counter
and8metadata protocols, including retained-capacity metadata[1], are unchanged.

The additive debug-only doc-hidden OOXML function
`literal_rejected_stream_allocations() -> Option<([u64; 3], bool)>` exposes these
scalars to the current Native/F295 diagnostic companion and OOXML controls.
It returns None before any ended observation and while an observation is active.
After end it returns the completed scalars and shared invalid flag until the next
successful begin resets them. A refused nested begin resets nothing. Checked
count/byte overflow invalidates the same observation and cannot produce valid
work credit. All state lives in the existing fixed thread-local ledger with no
new heap, source, path, model, owner or history root. Hook execution performs no
formatting or I/O. Release builds expose no getter or retained observation.

A distinct cfg(test)-only request substitutes L+1 at the same real reserve call
on a fresh byte Vec. After actual success, the real returned capacity exceeds L,
so it is recorded separately, the buffer drops, and the complete legacy path
runs. Compare the complete old result/count and observer events, keep retained
capacity and copied projection bytes zero, and report the actual request/capacity
separately from ordinary request bounds. Restore the test transport on every
exit and prove the next ordinary observation has no rejected allocation. This
is distinct from the existing actual usizeMAX CapacityOverflow control, which
retains its original failed-reservation meaning. No allocator failure, capacity,
physical bound or runtime outcome is inferred before actual execution.

Root adopts this precise additive debug diagnostic after actual independent
contract review, raw SHA256 `f80a7333e84febb855cc3c49a5b05266750b370ecb05320ae7315a1864ee5805`,
reported0defects and0smells. That review closed D302-W1's observation contract.
Its subsequent local implementation and execution are recorded below. Both
existing arrays and all ordinary
source/resource/error/numerical contracts remain unchanged.

The tracked review copy
`.claude/reviews/F-X302-rejected-allocation-contract-pass-1.md` has SHA256
`0f1b0eb9642ee32ad3ae2f40327c4b96032431b37dcb4d6de2dc0638ebfb7137`. It only wraps a Rust array transport type in inline code
for the prose gate. Raw bytes and the exact editorial mapping are retained in
`.claude/scratch/S96.1-design-inputs/f-x302/rejected-allocation-contract-1`.

## Local implementation checkpoint

F-X302 is prepared for `sprint-final-acceptance`, with Status approved and
delivery state in-progress. The immutable claim Base is
`d4c87502c4edd9b364e60d42a0526e05129c7c3c`. The retained safety stash is
`27f80584de1f7a06febb6bfafff8e9c5835c6c50`. A normal upstream fast-forward
and stash apply adopted F303 at `431787607b8ae19f8477c9826c6f016f77b67f8f`
and effective upstream `1f0a14f562b93432616abee2fd0f0c5c83199f40`, preserving
the claim history, current plan and both HLD intents.

Four actual old-kernel work controls reached their semantic preludes before
the intended zero-map assertion failed. The legacy fallback control passed.
The fixed local union contains13 unique Native/OXML cases from the actual
P4 six and P5 seven observations. Those include actual CapacityOverflow,
consumed extra-map sensitivity and restoration, typed-depth first-error refusal,
admitted deep-Field fallback, rejected L+1 returned capacity and lifecycle/
overflow controls. Earlier invalid wrapper, constructor-lifecycle and deep-Field
fixture premises remain failed historical observations, not product REDs.

The current ordinary DEV installed batch passed five Python and three unique
CLI cases, plus a separate no-environment invocation of the same CLI case.
This makes21 unique local cases, not22. Exact full ZIP-member equality holds
across the current Native, Python and CLI outputs from the same input. That
Native result is a current cross-consumer reference, not an independent
old-kernel baseline. The wheel has SHA256
`a195f365bf44edcd506910307018b42d612b07b6ebce4497d599fa0a897b2300` and native
payload `b4969bb239c2cbef4aa9256c2eb0cbdba2b15f4175feaab14ac9713892bdfcec`.
It supplies bounded functional evidence with debug assertions enabled, not
optimized release, timing or memory qualification.

Actual scoped Native/OXML/Python all-target/all-feature check, Native/OXML
strict Clippy, current format check and CLI all-target/all-feature strict
Clippy passed. The public controller completed all16 children with exit0 and
all final guards true. Owner formatting changed only line wrapping and a
trailing comma in the appended CLI carrier. No source behavior changed after
the independent whole microscope and its zero-finding affected pass. Both
actual reports are retained under `.claude/reviews/F-X302-implementation-pass-1.md`
and `.claude/reviews/F-X302-implementation-pass-2.md`. The first report's sole
HLD units finding is resolved by the second report.

Receipts and precise reused-source applicability are in the existing progress
record and `/private/tmp/rdocx-s961-f302-finish-1`. Actual public raw evidence is
`/private/tmp/rdocx-s961-f302-public-preparation-2/public-1`. Metadata adoption
changes only this plan and review copies after the executed source freeze.
The first tracked review copy has the authorized punctuation-only mapping
recorded in the finish packet, while its raw original remains unchanged. It does not rewrite earlier source maps or claim that all historical
map entries remain byte-identical after metadata adoption. All prior failures,
original counters, eight metadata units, three rejected-allocation scalars and
final numerical thresholds remain unchanged.

The final checklist item remains unticked. Final integrated workspace and
complete installed suites, typing/stub checks, all49 hash keys and7 pixel
controls, WASM/no-default-font builds, ordinary optimized performance and
memory campaigns, F286 calibration/history/omission gates, Native Office/SDK/
schema/Field/resource checks and package/archive/documentation/supply-chain
riders remain pending under their original contracts. F295's separate whole
provider,500-key catalogue and two audits remain pending. No final numerical
cohort, public whole-clock protocol, failure or carry is replaced by this local
checkpoint. No provider completion, Done status, ledger or issue closure is
claimed.
