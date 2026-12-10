# F-X304, Release the GIL for open, save and structural edits

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X284

Root approved this design after the source and semantic closure recorded below. Delivery remains pending and unclaimed. No source edit or execution follows. Frozen nonauthoritative proposal inputs and SOURCE_PINS.json are retained under `.claude/scratch/S96.1-design-inputs/static-design-batch-b-1` at capture HEAD2c7b0057. Revalidate affected source against the eventual consumer Base, especially F-X285/F-X286 and F-X290 integration, before claim and affected execution.

Q-S961-03 keeps all 26 stories in S96.1. This overrides F284's earlier capacity deferrals, not its source-fact caveats. Q-S961-04 retains the original four TOC sources and their missing proof. Q-S961-05 requires F286 repair before close, with no new carry. None approves a public API, profile, feature or output delta. Focused real work-count and functional diagnostics may coexist with other builds. Every qualifying elapsed/RSS observation runs once in the consolidated final campaign with authenticated ordinary artifacts, original cohorts/orders/thresholds and fresh host admission. No private size, counter or loaded-host observation is a timing pass.

## Problem

PPT Python presentation.rs946/959/1002/1019 keeps native open/from_bytes/save/to_bytes attached. Word document.rs517/13202/13207 does too, while path save/to_bytes already detach. Word stream save13350 calls native to_bytes attached before Python write. Slides.add_slide/add_slide_at/remove in rpptx-py/src/slide.rs1355/1390/1545 performs candidate native edits attached. Many other checked edits/renderers already detach. This is a concurrency repair, not a proved single-thread speedup.

## Spec reference

- docs/hld/10-bindings-spec.md, The PyO3 lifetime problem and Python API shape.
- docs/hld/03-architecture.md, native/binding publication boundary.
- PyO3 locked0.29.0 pycell.rs borrowing/From<PyBorrowMutError>, and existing threaded control helper in PPT test_documented_examples.py1080.
- F284 F304 qualification of destination branches and already detached methods.

## Approach

Detach only Rust-owned native work. For Word constructor/open, extract PathBuf or execute binary stream.read while attached, then detach native open/from_bytes, map native error and construct PyDocument attached. For from_bytes, retain the borrowed immutable bytes for the synchronous detached call under PyO3's proven Ungil bounds, or own exactly one Vec if required by that signature. Do not retain Python Bound objects in the closure.

PPT constructor(path), from_bytes, path save and serialize detach the corresponding native call. None constructor uses the existing template path detached as well. Word stream save detaches only inner.to_bytes, then performs PyBytes construction, stream.write and short-write validation attached. Path PDF rejection and all Python extraction errors precede detach exactly as today. No callbacks run without the GIL.

For the three named PPT slide operations, validate Python layout/slide membership and capture indices attached, clone/stage/edit the existing Native candidate detached, then prepare owner paths, build Python results and publish attached after success. Keep survivor logic and counts unchanged. Existing detached edits are unaffected controls. Use fallible actual PyO3 borrow acquisition at newly concurrent manual borrow sites so conflicting mutable access raises the existing RuntimeError channel rather than blocking or causing a Rust expect panic. The Rust mutable/immutable guard remains live throughout detach. No internal core Mutex or unsafe Send promise.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Word open | Document(path=None), open(path_or_binary_stream), from_bytes(bytes) | Extract/read attached, native open detached, install attached | Path/bytes/stream success and refusal |
| Word save | save(path_or_stream), to_bytes()->bytes | Path branch already detached, stream native stage newly detached | Same source, callback/short write, held handles |
| PPT I/O | Presentation(path=None), from_bytes, save(path), to_bytes | Native errors mapped attached, ownership construction unchanged | New/opened/encrypted/invalid input |
| PPT structural | Slides.add_slide(layout), add_slide_at(layout,position), remove(slide) | Membership first, native candidate detached, owners publish attached | Held/fresh/removed/foreign-layout/refusal |
| Existing render/edit | Existing detach callers | No refactor merely for consistency | Paired unchanged controls |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Public signature | All current arguments, None/defaults, bytes/path types and return values unchanged | Binding methods and installed stubs | A304-1 |
| Concurrency | Independent Python thread progresses during actual native work. Conflicting mutable access raises RuntimeError through PyO3 borrowing, never silently waits | pyo3-0.29.0 pycell.rs747-768 | A304-2/3 |
| Error/callback | stream.read/write and Python conversion stay attached, preserve exact first error and write count | document.rs517/13350 | A304-4 |
| Publication | No Python result or owner revision published until native success | Existing candidate/prepare/publish | A304-5 |

## Dependency readiness

F-X284 is actually done at its integrated local provider checkpoint f04357ff, with the complete reviewed ranking and final rider debt preserved. Approval alone is not implementation readiness. Shared owners must acknowledge the final canonical contracts. F285/F286 memory/Source protocols and F291/F294 comparison ownership are not replaced. No new formal dependency is silently added by a shared file or final evidence requirement.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|
| A304-1 | Word/PPT path/bytes, no argument/default templates, save output | Same public type/signature/package/member result | Installed bindings/native/CLI control | fx304_io_detach_same_result | Strict mypy/stubtest/API union |
| A304-2 | Real sufficiently large valid input, actual native I/O | Existing GIL helper proves Python progress with old attached RED | Each named new detach branch | fx304_open_save_release_gil | Final threaded packaged-wheel checks |
| A304-3 | Actual detached edit while another thread accesses same document | Exact borrow-error class, no deadlock or partial state | Word save/PPT slide edit | fx304_conflicting_borrow_is_checked | Host/FFI safety union |
| A304-4 | Stream callback raises/returns nonbytes/short write, bad path/late graph | Same first exception and file/source sentinel | Word stream/native failures | fx304_python_callbacks_remain_attached | Full installed runtime |
| A304-5 | Add/insert/remove slide with foreign and surviving handles | Same owner lifetimes/native result and atomic refusal | PPT structural routes | fx304_slide_edit_held_fresh | Native/installed consumer union |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Callback | Read/write Python object reenters an unrelated document | Callback attached and ordered, no native leak | Moving Python code into detach |
| Borrow | Shared live object during nontrivial detached edit | Actual checked error and held state | Panic/block/race replacing borrow checking |
| Type/None | path=None versus bytes versus binary stream | Existing factories/defaults and exceptions | Treating None as empty bytes |
| Structure | Insert before held slide then remove sibling | Original destination/lifetime semantics | Publishing owner state before candidate success |

## Rejected alternatives

- Core Arc<Mutex<Document>> is not needed and changes Native API semantics.
- Blanket detach around Python callbacks is invalid.
- Claiming all Word save paths already detach is false.
- New timing ceilings or a single-thread speed claim are out of scope.

## Test plan

**Test gate, verbatim**: regression with a threaded binding control.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local | Threaded/regression | Existing PPT GIL helper and new named Word/PPT cases in existing Python carriers | Old attached source functional success followed by absent-progress RED, repaired GREEN |
| Local | Native/Python | Same actual inputs and checked candidate results | No changed error/owner/source output |
| Final | Binding risk | Both current ordinary installed wheels, typing/stubs and threaded carriers | GIL/borrow/FFI correctness, not only compile Ungil |
| Final | Consolidated | Existing originals and full qualification | No per-worker elapsed benchmark |

Use existing test modules and integration entrypoints. No extra test binary, binary fixture, worker-wide suite or per-story external oracle campaign. Deterministic work controls count actual completed scans, copies, decodes or jobs, not constant function-entry tokens. A source compile failure is not semantic RED. Public success and full semantic checks precede the intended old-source work failure. Final measurements preserve each original ordinary baseline and full public boundary.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md

## Risk routing

PyO3/public binding/shared-owner and error-publication rows apply. Final real installed runtime/typing, held/fresh and callback tests required. Same-source Native/CLI checks are controls, not proof of actual GIL release. No external native Office campaign is earned solely by this output-neutral scheduling change.

## Hash harness

All49 keys and7 pixels unchanged, plus full saved member equivalence for named methods. Concurrent schedules must not alter document serialization or deterministic rendering.

## Implementation checklist

- [x] Root reconciled the selected source contract and answered design decisions. Actual implementation and final qualification are still pending.
- [x] Revalidate source pins, actual dependencies and shared file leases before claim.
- [x] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair.
- [x] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [x] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately.
- [x] Update exactly the HLD worklist, then obtain an actual independent microscope.
- [x] Integrate applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f304-impl-1`, with installed stubtest, strict mypy, release-profile wheels and WASM pending at the sprint gate.

## Contract closure

No public operation is inferred from a similar name. Every changed producer is mapped below to its actual consumer and observable failure/positive controls. Unknown optional proof declines to the existing complete path. A prefix or cache hit never supplies missing Source, Field or resource authority. No method, budget or threshold is implicitly changed by this proposal. Old reported times, estimated memory multiples and stale target sizes remain external claims, not current evidence. Unresolved rows below block approval where marked.

## Open questions

None. Engineering assumptions above are proposed for Root technical review, not separate user policy decisions.


## Manual borrower closure before approval

The actual PPT collection edit methods acquire a live presentation borrow
through child objects. For example slide.rs:1364/1404 uses borrow_mut, while
other held child objects can reach manual borrow/borrow_mut in presentation.rs
and sibling modules. The new detached mutable interval admits another Python
thread, so generated root-method PyO3 checks alone cannot establish the
promised RuntimeError for those independent child objects. Before approval,
freeze every reachable manual root-borrow consumer and exact fallible
propagation, including scalar-return getters whose private Rust return type
may need PyResult. Keep Python return values/signatures unchanged on success.

This is a technical source roster obligation already required by A304-3, not
a new user policy choice or observed concurrency failure. No broad claim that
all existing code panics is made. Paired old/new threaded controls must prove
actual conflicting access and retained held/fresh state after the implemented
change. Existing already-detached methods remain separately attributed
controls. No source patch, thread, product test or GIL observation ran here.

The independently reviewed source rosters now identify 326 PPT and 207 Word
manual root borrow sites, with 40 PPT and 43 Word Rust return propagations.
Keep existing conditional borrow order, Python success values and stale or
foreign handle errors. A conflict at the actual root acquisition maps to
RuntimeError. Word save and to_bytes take mutable guards. The equivalent PPT
methods take shared guards, while PPT structural edits take mutable guards.
See `../reviews/F-X304-manual-borrow-contract-pass-1.md` and
`../reviews/F-X304-word-borrow-contract-pass-1.md`.

The selected sequential borrower and detachment stages use the reviewed
progress discriminator below. Authenticate the GIL-enabled interpreter before
inferring that the attached predecessor excludes another Python thread.
Scope the iterator no-advance control to refusal before its increment.
The default workload must yield an observed native interval for timing-free
progress credit. An interval missed by the observer is unqualified.

Affected review `../reviews/F-X304-child-drafts-pass-3.md` closed the two
source findings in the revised proposal. Both arms use the same authenticated
GIL-enabled CPython 3.12 build. Bind effective PyO3 configuration and linked
interpreter inputs to the interpreter loaded in each actual process before
arming the observer. The Word iterator preserves its index on count refusal
and retains the existing order of later increment and capture failures.
Each fixed default route calls its real factory once per frozen invocation.
The predecessor needs an in-window request. The candidate needs completed
Python work inside that same call's native interval. Actual overlap for the
fixed Word and PPT constructors remains an open runtime premise.


## Selected whole-story implementation contract

Root approves the complete F-X304 contract after the actual independent PPT
and Word borrower reviews, the affected successor3 review and semantic closure.
Retain this one registered parent, all five A304 acceptance rows and the same
formal dependency on F-X284. The two unregistered child proposals are selected
as sequential internal implementation stages, not additional stories or formal
edges. No child claim, tracker, design record or completion count is created.
Their evidence is retained under
`.claude/scratch/S96.1-design-inputs/f-x304/child-drafts-3` with manifest
`c42337ba0b8eb099a7497d4fceac733e408ed16f4c96203c6cea4e6da0d4dd3d`.

Stage1 performs the complete real root-borrow safety migration in both families
before stage2 enables any new detach. The existing reviewed borrower packets
and the exact source rosters are its implementation worklist. All533 production
root sites keep their original guard kind, acquisition phase, conditionality
and lifetime. The527 Py<T> sites use try_borrow(py) or try_borrow_mut(py), while
the six Bound sites omit the token. The83 private Rust return propagations
preserve public Python success types and values. Nonroot and test-only sites
are not mechanical conversion targets.

Preserve the PPT SlideCollection.index extraction/foreign checks, then acquire
the actual root guard before its old validation mapper. Borrow conflict is
RuntimeError outside the ValueError mapper. Preserve Word conditional cached
counts and both guard lifetimes, Option-none no-acquisition behavior,
set_style's existing transpose, and actual stale/native error order. Iterator
count refusal preserves its index. Later capture/bind/item failures preserve
the old advancement. Missing/default properties remain successful old values,
and a borrow failure never becomes absence, an empty collection or KeyError.

Stage1's focused controls use real held public children and real shared/mutable
root guards in existing binding test carriers. Check actual conflict errors
and compatible shared reads, release the guard, then compare held/fresh and
saved/reopened state. The genuine stage1 controls, affected scoped checks and
source review must pass before applying stage2. This is an internal safety
checkpoint and cannot mark this parent completed or unblock another story.

Stage2 selects the exact native-only captures and attached publication schedule
in the reviewed detachment proposal. Word path extraction and binary stream
seek/read/type-check/one existing Vec copy remain attached. Document default
uses native new, path uses native open, bytes and stream use native from_bytes,
then installs the wrapper attached. Borrowed immutable PyBytes stay alive for
the synchronous detached call. Word stream save resolves write first, detaches
only inner.to_bytes, then creates PyBytes, writes once and checks short/invalid
write results attached. Existing Word path save and to_bytes retain their
already-detached attribution and mutable guard.

PPT default/path/bytes constructors detach only their actual native call.
Save's PDF suffix check remains before native save. Save and to_bytes keep
shared root guards. Slides.add_slide/add_slide_at/remove retain original
argument, foreign-membership, layout/slide and position validation order.
Keep a continuous actual mutable root guard outside detach. Clone and edit the
real Native candidate inside detach using only Native references and Rust
indices, then perform existing survivor/owner preparation, Python allocation
and publication attached after success. No drop/reborrow gap or Python callback
inside the detached closure is permitted. Failure drops unpublished state.

The reviewed OBSERVATION_CONTRACT.md defines the exact single-use invocation
markers and actual Native intervals for every new branch, including both fixed
default factories. Adopt it as the source-bound local progress discriminator.
Use the same authenticated GIL-enabled CPython3.12 build in both arms, joining
effective PyO3 build/link inputs to actual process identity before arming.
Predecessor absence needs a real in-window attachment request and correct
native/public result. Candidate credit needs completed Python work wholly
inside that invocation's actual native interval, plus the actual held-root
shared/mutable conflict result where applicable. Callbacks, joins, readiness,
outer batches, synthetic delays and another branch supply no such credit.

Each fixed default constructor runs once per frozen invocation. A missed
request or overlap remains unqualified, with its actual outcome retained.
This runtime gate is not asserted to have passed by approving its callable
source/test contract. Join with attachment released after exit. Preserve real
native errors/panics and mark aborted intervals ineligible. No shipping observer,
new file/module/trait, unsafe Send or core Mutex is introduced.

All A304-1 through A304-5 remain conjunctive, including each original public
branch, default/signature, callback/first error, owner/held/reopen, real native
progress and both ordinary installed wheels. The reviewed source rosters are
not runtime coverage. Actual target compilation, local semantic-before-work
RED/GREEN, borrow controls, independent implementation microscope and scoped
checks remain due. The full installed/thread/typing/archive/WASM/hash/pixel
union remains final. No numerical timing or memory gate is discharged here.

The contract closure pass found no unresolved product choice. Public operations,
arguments, guard kinds, error placement, imported/held state, source worklist,
HLD impact and risk riders are concrete. Design approval supplies no new source
lease, implementation completion or final qualification. Revalidate actual
source/provider identities at claim and preserve existing sprint leases.
