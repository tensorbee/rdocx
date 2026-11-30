# F-X392, Make moved footnote reference comparisons safe under exact native identity

**Status**: draft
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X406
**Test gate**: regression

## Problem

Q-S961-INT-144 registers MOVED-REFERENCE separately from the existing F-X287 Word-save repair. The intake describes an attributed donor Word failure and a proposed pending-reference-count refusal. Neither establishes a current integrated-source failure, proves that every repeated reference is unsafe, or authorizes narrowing the existing comparison APIs. Four constructed pairs now have authenticated current public CLI pending XML and resolved graphs, as recorded below. Version/action/package-bound Word discrimination, authentic donor coverage and the remaining consumer and selector cases are still required before selecting a safe exact-identity producer or a specifically approved atomic refusal.

Current `comparison.rs:6450` reconciles actual custody units. `compare_footnote_parts` at6711 compares actual signed normal-owner ids and reference inventories. `verify_footnote_destination` at7262 checks actual resolved destinations. These are existing safeguards, not native opening evidence. A new note after an existing note is a mandatory successful positive beside any proposed refusal. The draft does not select a producer change or a refusal predicate.

## Spec reference

- `docs/hld/14-development-backlog.md:10611-10625`, the complete F392 registration, four shapes and native/identity requirements.
- `docs/hld/03-architecture.md:1898-2002`, physical reference and definition ownership, V1 custody, complete selection, pending lifetime and source preservation.
- `docs/hld/04-opc-and-packaging.md:2081-2135`, qualified endpoint placement, reference payload, namespace closure, relationships and endpoint-only settlement.
- `docs/hld/10-bindings-spec.md:3379-3436`, shared Native/Python/CLI comparison and resolution contracts, per-element selectors, ownership and atomic refusal.
- `docs/hld/12-testing-strategy.md:7-27`, original45A/14G, RC3, independent Q-A430-28, actual Word and current-consumer qualification.
- `.claude/plans/F-X287-design.md`, approved V1/legacy/current pending-work contract and original45A/14G crosswalk. Its local evidence and pending final evidence remain distinct.
- `.claude/scratch/S96.1-github-intake-20261117-1/MATRIX.md:92-99`, N11/N12/N14/N15/N16/N18. N11 is a donor claim and candidate, N12 requires success, N14 retains actual membership/selectors, N15 is historical supplemental evidence, N16 requires exact native provenance, N18 retains unresolved final gates.

## Approach

### Selected preparation and decision boundary

This draft selects source-qualified characterization and a bounded data-only preparation plan. It grants no execution, claim or product change. Before approval, authenticate four frozen original/edited pairs, obtain their actual current public results and pending packages, and independently classify the actual native observations. A build or fixture failure is not product RED. An old source check refusing before the hypothesized frontier must retain its exact error and unvisited stages.

Use existing public construction where it can express the fixture. `Document::create_footnote(&ContentLocation, &str) -> Result<i32>` at `document.rs:41472` appends a reference to a checked direct body paragraph. `create_footnote_at(&StoryRunPosition, &str) -> Result<i32>` at41489 accepts actual body/table-cell run boundaries. Retain their actual returned ids and source graph. `move_footnote_before` at42571 reorders definitions and does not itself prove body-reference movement. Where a public factory cannot place the intended source shape, construct ordinary input XML in an existing test carrier, admit it through the normal public reader and qualify physical references independently. Do not hand-create custody evidence, transplant Source authority or relabel definition order as reference order.

The four inputs are distinct: insert a new referenced note before an existing reference, insert one after it, exchange two distinct referenced notes, and move a sentence carrying an existing footnote. Give each note distinct text and unrelated sentinels. Freeze full input hashes, actual normal definitions, reference occurrences, relationship targets and exact intended before/after destinations. Include paragraph/run placement and reference text context. No equality, ordinal, author/date or text match may create owner authority.

The next proposed diagnostic belongs in existing comparison/private Document or regression carriers. Its observation contract is actual public `compare_with_options`, actual pending serialization, actual all-story revision listing, both resolution actions and save/reopen. Record each reached boundary independently. An independently assessed source protocol and explicit runtime grant are required before running it. No new module, product file, hook, mode, API, quota or resource investigation is proposed.

### Unselected mechanism alternatives under Q144

A safe producer must retain exact actual destination identities and all current source/custody checks while producing a natively safe pending representation. Before selecting it, name its exact changed private callable, operands, returned ownership, physical wrapper placement, source-offset transformation, complete caller census and old-error order. No such implementation is selected by this draft.

A narrow atomic refusal is an alternative only after current/native facts and explicit contract adoption establish its exact domain. The historical checkpoint preparation proposed returning operation-local reference limits from `compare_footnote_parts` and checking the final staged candidate. That historical count-based candidate is retained as an unapproved alternative, not copied into a selected contract. Input1/1 and pending2 counts alone prove neither native invalidity nor identity impossibility. Any future chosen predicate must preserve the required new-after success and genuinely supported repeated references, name its exact error and placement after existing reached errors but before publication, and be independently assessed before product edits.

The snapshot at `.claude/scratch/S96.1-restart-20261116-1/CP51-s961-f392-design-preparation1/F-X392-design.md` is historical design preparation. This canonical file is the sole current plan. Its conditional signatures, source coordinates and candidate recommendation are not approval or current runtime evidence.

### Existing callable and transaction correspondence

`Document::compare(&mut self, edited: &Document, author: &str, timestamp: &str) -> Result<Vec<ComparisonDiagnostic>>` delegates to `compare_with_options` with `ComparisonOptions::default()`. The latter adds `options: &ComparisonOptions` and retains the same return. At `comparison.rs:1156-1168`, timestamp/options validation, both `comparison_input` preparations, completed-marker retirement/reconciliation and preflight retain their current order. A future change must preserve every old reached error, lazy/no-op branch and sole successful publication boundary. Do not publish a candidate to inspect it.

`footnote_reference_sites` at4241 observes actual qualified physical sites across its existing admitted parts. `compare_footnote_parts` at6711 owns its real original/edited/candidate/metadata/diagnostic operands. `bind_note_reference_revisions` at7100 requires real reference sites and admitted wrappers. `verify_footnote_destination` at7262 resolves a candidate and compares actual note graph and owner facts. These existing functions supply the bounded source correspondence. A selected mechanism must reconcile its actual callers again on the claim Base.

The public resolver signatures remain `accept_all/reject_all(&mut self) -> Result<usize>`, author variants taking `&str`, inclusive RFC3339 date-range variants taking `start: &str, end: &str`, and id variants taking `id: i32`. `revision.rs:545-612` stages a candidate, prepares it and validates actual custody before resolution. Returned counts are real modeled revision elements, not owner, token or reference counts. No persistent token becomes a selector.

## Consumer map

| Rule | Entry and output | Context and ownership | Required lifecycle |
|---|---|---|---|
| Produce pending comparison | Native `compare` and `compare_with_options` above | Default and explicit Run/Word/Character, existing ignore flags, actual prepared original/edited | admitted input, pending model/package, held/fresh, save/reopen |
| Python comparison | `crates/rdocx-py/src/document.rs:15256`, Native call at15286 | Existing option parsing and staged publication, existing diagnostics/error translation | same frozen pairs, receiver/edited/held state and both saved destinations |
| CLI comparison | `crates/rdocx-cli/src/commands.rs:1995`, Native call at2037 | Existing precomparison observations, output publication and error/count vocabulary | same pairs, actual output bytes and output absence or preservation on error |
| List and select | Native `story_revisions`, Python `revisions`, CLI revision listing at1776 and existing resolution commands | Current element ids and actual authors/dates, complete-unit rules | pending and reopened membership, all/author/date/id, both choices and mixed orders |
| Resolve destination | Native resolver signatures above and their existing binding/CLI routes | Immediate-input staging and source ownership, actual count/error semantics | accepted edited graph, rejected original graph, saved/reopened graph, subsequent actual zero revisions |
| Preserved domains | Existing ignored-footnote, legacy, special, unused, unowned and opaque routes | Existing preflight and complete pending-work scan remain authoritative | source bytes, relationships/settings and unrelated owners unchanged |

No public addition, signature/default/None behavior, enum or binding payload change is proposed. Native remains the semantic owner. A selected new refusal would still be a public behavior change requiring explicit compatibility and Native/Python/WASM SemVer accounting even with unchanged signatures. No binding-only rejection is allowed. Endnote topology and excluded XML placements retain their existing contract.

## Behavior contracts and evidence

| Domain | Required behavior | Source and evidence state |
|---|---|---|
| Exact identity | Actual signed note id, physical reference occurrence, owning relationship and unique normal definition stay associated. Omitted and explicit normal types apply at every signed id | `comparison.rs:4241,4432,6711`, static source facts only |
| V1 | B encloses one actual qualified reference-only run in its admitted revision wrapper, N is empty in the actual first normal-note paragraph. P/D/O, token and pair fields retain their existing meaning | HLD03:1910-1938 and F287. O remains provenance, never current lookup |
| Legacy and complete selection | Missing N or orphan B cannot acquire authority from adjacency, counts, author or time. Partial unit selection refuses atomically | Existing F287 Q29/Q-S961-02 and resolver contract unchanged |
| XML placement | Preserve qualified run/reference/wrapper parent grammar, schema order, endpoint-only edits, aliases/default scopes and opaque siblings. No general leaf scan or new admission grammar | HLD04:2081-2135, real qualified source parser and existing destination checks. Reopen alone is not schema proof |
| Transaction | Failed compare or resolution preserves its immediate original and edited inputs, package/relationships/settings/model/caches and actual held-object policy. Earlier successful operations remain committed | Existing staging and publication. Exact error precedence must be qualified |
| Native facts | Existing Word16.114.4(26110224) prepared A/B/C observations include N loss and O9/current2 renumbering | F287:74-84. They prove those source-bound observations only, not this producer or four moved-reference cases |
| Historical limits | Original45A/14G, RC3 failures, both new-output Word families and independent Q-A430-28 remain due as recorded | F287 and HLD12. No count of supplemental scenarios, SDK success or empty diagnostics replaces them |

Numbers are identities and actual element counts, not converted units. No rounding, numerical conversion, performance claim, allocation-absence claim or new bound is introduced.

## Dependency readiness

The registered formal dependency is **F-X406**. Root accepted its local provider prefix at7f1b02d3 after source integration5551f541 and the reconciled status policy run passed256 tests with2 skipped. This supplies the genuine donor-consumer prerequisite for separately reviewed F392 diagnostic preparation only. F287 remains a shared contract and native-evidence constraint, not a formal dependency or an implicitly completed provider. F392 remains draft and unclaimed, with Q144, its product choice, all acceptance rows and final gates open. Preserve the integrated F388 and F406 changes on any later claim.

Before claim, reconcile the current integrated Base, approved mechanism and resource ownership with active workers. Approval of this draft would not supply native evidence, a Source lease or a compiler lane. No claim is authorized while the product choice remains open.

## Acceptance criteria

| ID | Setup | Required result | Consumer/evidence |
|---|---|---|---|
| A1 | Four actual current pairs and their admitted graph | Distinguish input, preparation, pending producer and resolution frontiers with frozen identities. No inferred current RED | N11, Native source/artifact/input receipts, pending qualification |
| A2 | New note before existing reference | Safe exact-identity producer or explicitly approved bounded atomic refusal after native discrimination | N11, all consumers and actual Word pending/action/output |
| A3 | New note after existing reference | Successful comparison, exact pending owner/reference graph and both exact destinations | N12, required positive, cannot be replaced by refusal |
| A4 | Swap two distinct notes and move footnoted sentence | Separately qualify each real physical movement. Any refusal needs its own proven scope and explicit adoption | N11, exact reference/definition graph and native actions |
| A5 | Run/Word/Character, default and relevant ignore controls | Existing supported grammar/defaults/source checks, truthful diagnostics and actual revision membership | N14, same-input Native/Python/CLI |
| A6 | All/author/date/current-id selections, full and partial units | Actual element counts and selectors, complete-unit atomicity, both actions/orders and immediate-input preservation | N14, public resolver lifecycle |
| A7 | Legacy/V1, N loss/current-id renumbering, retained/unowned/special and repeated references | All existing ownership, pending-work, source and cleanup rules remain intact. No global two-reference rejection | F287 crosswalk, independent Q28 unchanged |
| A8 | Held/fresh/save/reopen, later compare and unrelated note/story sentinels | Exact physical owners and destinations, real zero actual revisions after resolution, opaque/unrelated bytes and graph preserved | Native/Python/CLI and source/package assertions |
| A9 | Version/action/package-bound Word and final SDK/public checks | Actual native opening/save/actions on new producer outputs, no repaired prompt and no self-check substitution. Retain full original acceptance and failed history | N15/N16/N18, final gates pending |

## Test matrix

| Case | Combination | Discriminator |
|---|---|---|
| C1 | Existing note A plus new B before, distinct ids/text | Rejects silent identity reassignment and mistaken definition-order proof |
| C2 | Existing A plus new B after | Rejects a global shared-reference or two-note refusal |
| C3 | Swap A/B references, then moved sentence with its real reference | Rejects text/ordinal matching and a before-only patch |
| C4 | Legitimate one/many references to a common owner, original unused and newly unreferenced definition | Retains existing success/refusal boundaries without inferring safety from counts |
| C5 | Each shape with default and explicit granularities, same frozen input across consumers | Rejects wrapper-only policy or context drift |
| C6 | Versioned and admitted legacy histories, selectors and both mixed-author orders | Rejects token-as-selector, missing-proof upgrade and premature marker retirement |
| C7 | Invalid timestamp and existing malformed/unsupported owner beside a proposed new check | Rejects changed first errors and partial publication |
| C8 | Genuine native pending/save/action/reopen with full physical owner graph | Rejects library self-consistency offered as Word safety |

Use existing test carriers. Exact test names and literal current inputs must be frozen and independently assessed before the first build. The draft names cases, not executed tests. Risk-based combinations retain all four shapes and required success without promising every Cartesian permutation.

## Rejected alternatives

- Globally rejecting two references or all movement violates A3 and existing supported repeated references.
- Renumbering destinations, cloning definitions or equating token/O with current identity changes the promised graph.
- Treating a donor refusal, attributed Word claim or internal resolution success as current native evidence cannot decide Q144.
- Inferring legacy owner/baseline proof from a neighboring reference or pending count violates the existing contract.
- A new framework, module, public API, Source authority or resource experiment does not resolve this bounded product decision.

## Test plan

The backlog test gate is **regression**. The bounded current public CLI characterization below has executed. Other required consumer, selector and native gates remain pending.

| Stage | Planned check | Evidence required |
|---|---|---|
| Before approval | Current-source and native discrimination of C1-C3, independent interpretation | Actual source, inputs, first Results, pending graph and Word receipts, then exact mechanism amendment |
| Local baseline | Scoped `cargo check -p rdocx --all-targets`, one existing test-binary build/catalogue and bounded named bodies | Genuine admitted semantic RED if a product defect exists, separate setup/refusal/unvisited stages |
| Local repair | Same inputs and applicable controls, actual meaningful compiled mutants, scoped strict Clippy/fmt/prose/adapter/diff | Old/fixed hashes, exact restoration and first deciding assertions. No surrogate kill |
| Public consumers | Installed Python and CLI same-input lifecycle cases using existing carriers | Actual option/context/count/error/held/save/reopen agreement |
| Final integrated | `/verify --full` and consolidated sprint riders | Hash49 unchanged unless a separately reviewed intentional delta, seven samples, schema/SDK, typing/bindings/WASM/CI/package/native gates |
| Final native | Actual Word version, input/output hashes, action sequence, prompt status, saved/reopened pending and destinations | Both new-output families and applicable original45A/14G, RC3 and Q28 obligations retained. No automatic closure from this feature |

## HLD impact

Implementation must update these existing note-comparison subsections only after a mechanism is approved:

- `docs/hld/03-architecture.md`, physical reference identity and comparison transaction.
- `docs/hld/04-opc-and-packaging.md`, note source/relationship/custody publication.
- `docs/hld/10-bindings-spec.md`, shared comparison/resolution behavior and any explicitly selected refusal.
- `docs/hld/12-testing-strategy.md`, exact local/native scope and retained final gates.
- `docs/hld/14-development-backlog.md`, F392 contract reconciliation under integrator ownership.

This drafting task changes none of those files.

## Risk routing

| Matched trigger | Required reading and added final concern |
|---|---|
| Parser/serializer and XML relocation | HLD04 and HLD06 preservation strategy. Qualified parent grammar, schema sequence, exact opaque round-trip and source namespace closure |
| Shared semantic behavior | Differential-testing composition guidance. Same frozen input across Native/Python/CLI and actual lifecycle, context and atomicity observations |
| Compatibility/grammar and public behavior | Design validation and HLD10. Zero/one/many, legacy/V1, admitted/refused boundaries, current errors and explicit SemVer assessment if refusal selected |
| External native comparison | Differential-testing provenance. Actual pinned Word version/actions/packages, separate native opening, schema validity and internal agreement |

No binding implementation change or new public callable is currently proposed. If the selected mechanism changes that fact, revise the contract and risk routing before approval. Ordinary integrated binding/WASM/package gates remain due. No performance or resource-work rider is added by this draft.

## Hash harness

No baseline is changed by design preparation. A selected safe producer may intentionally change moved-reference pending bytes, and a selected refusal changes observable success/error behavior. Freeze each actual delta and review it as a labeled behavior change before integration. Never repin immutable49 or seven samples to hide an unexplained difference. All unaffected entries remain byte-identical, and final integrated evidence remains due.

## Implementation checklist

- [x] Read registration, current callable correspondence, shared custody contract and design/risk/differential workflow.
- [x] Map all four current shapes and intake N11/N12/N14/N15/N16/N18 without new formal dependency.
- [ ] Authenticate exact current pending/native facts and preserve every first-error/unvisited boundary.
- [ ] Close Q144 with an exact source-qualified mechanism and independently reviewed public compatibility decision.
- [ ] Reconcile claim Base, callers, resources and complete private signatures/placement before product edits.
- [ ] Freeze actual named old/fixed discriminators and obtain legitimate implementation/compiler leases.
- [ ] Implement approved mechanism, all consumer/selector/source/atomicity controls and meaningful mutants.
- [ ] Update the HLD impact list, complete scoped checks and independent microscope.
- [ ] Prepare/integrate through the normal workflow, retaining final native/full-sprint debt.

## Open questions

| ID | Affected rows | Decision and recommendation | State |
|---|---|---|---|
| Q-S961-INT-144 | F392 A1-A9 and preserved F287 contract | Prefer a proven safe exact-identity producer. If actual discrimination establishes a necessary bounded refusal, adopt its exact predicate/error/call boundary explicitly while retaining new-after success. Counts or donor claims alone cannot decide | OPEN, blocks approval and implementation. No new Q-ID allocated |

## Contract closure result

This is a draft, not implementation-ready or approved. Current callable and consumer correspondence is recorded, but the producer-versus-refusal decision, authentic four-shape current/native outcomes and selected private algorithm/caller contract remain unresolved. The data-only diagnostic preparation can proceed only under a separate scoped assignment. No current product RED, native success, policy waiver or formal dependency completion is claimed. Full F287, Q28 and sprint-final obligations remain intact.


### Q-S961-INT-1137, F392 CLI destination reference placement discriminator

Register this S96.1 controller-verification finding under F-X392. INT adopts independent `.claude/reviews/F-X392-cli-controller-pass-1.md`, SHAf503e546f2bc9c89887faa0c240d56624a1a1362f4e1348fa5e49c78065fe1d7, one controller defect and zero product defects, smells or nitpicks. Frozen runner9f3b0115 records actual reference routes but its deciding destination projection omits their position within a paragraph. Moving a reference across text or runs can therefore preserve whole-paragraph text and falsely satisfy physical destination equality. No product, CLI or target execution has occurred.

Strengthen the deciding projection with stable text-relative placement and qualified containing-grammar predicates. Distinguish the misplaced reference while accepting benign run segmentation and namespace spelling. Retain signed identities, actual part, definition/special identity and text, sentence/sentinel order, relationships and real reopened second-comparison membership. Do not replace this with raw ordinal-path equality or change fixtures, product APIs, Source authority or comparison policy. Demonstrate the positive and misplaced-reference distinction as ordinary data preparation before execution, then obtain independent affected review of the corrected frozen controller. Preserve prior protocol/controller packets, Q144 OPEN, draft status, constructed-input limits and every actual/runtime/Native/Word/final gate. This repair selects no F392 producer or refusal mechanism.


## Current public CLI characterization, 2026-11-27

INT adopts independent .claude/reviews/F-X392-public-cli-runtime-pass-1.md, SHA2cfcda837f84e9b9c683863ac6f21be6ef61d8030dc27bf2c2a5ce40101bf585, zero defects, smells and nitpicks. Root actual session5225 ended0. The frozen runner3/source epoch7d6cb34d with comparison4bed3ced, revision57bb and governing plan426045bb produced sixty directly waited successful children: two version observations, two builds and56 public CLI operations. Root authenticated all524 runtime payloads, SHA6a7f5c3478edd362f58f7a5ddf554e232c451b0368c7759462cf92f832ee0fff, in .claude/scratch/F-X392-cli-runtime1-20261127. Later review and claim commits changed no pinned source role during that execution.

All four constructed pairs pass normal reading, pending comparison and reopened element listing. New-before and new-after each retain7 actual insertion revisions. Swap and moved-sentence each retain8 actual body move revisions. Both independent resolution branches return the actual7 or8 physical count, match their corresponding destination's text-relative reference placement, qualified run/container ownership, sentence/sentinel sequence, signed normal/special identities, definition text and footnote relationship, and leave no revisions. All eight actual second comparisons also return zero revisions and reopen with empty lists. Ordinary outputs add the normal styles bundle, so this is selected destination/note-graph equality rather than whole-package byte identity.

These successful current-source observations are CLI characterization, not semantic RED, product repair, a selected Q144 mechanism or approval. The input ids2/3 are constructed rather than authentic Word identities, and the swap exchanges complete sentence paragraphs rather than a recovered reference-only donor. No in-memory held-object atomicity, actual Word opening/save/action, Source authority, schema validation, nondefault granularity, ignore options or selector matrix is qualified. F392 stays draft and unclaimed, Q144 remains OPEN, and all original F287/native/final acceptance remains due. Do not rerun this unchanged default CLI batch solely for this results annotation. A changed producer or input requires the affected actual qualification.


## First actual installed Word branch, 2026-11-28

User authorized a dedicated installed Word session and removed blanket work holds. Actual About Word16.115.2(26112215) matched installed metadata. The exact frozen new-after pending copy opened without repair, saved to a distinct local output, closed, reopened without repair and closed to Word home. Output SHA980b3b69d94869e4d16a08b3560ab065477e8f837a86af5cf08d400ff813982b is14295 bytes. Original20 frozen inputs remain exact. This is historical producer7d6cb34 evidence, not a current integrated producer or final native pass. Individual action UTC timestamps were not separately captured and are not invented.

Independent factual pass1, report54f25e927374b5164eb32f121294a230a6d709389ee84434956da4ddac0d25e3, establishes no new product defect, smell or nitpick. Word changes normal IDs2/3 to1/2 while retaining distinct literal note associations, paragraph1/2 and offset36, qualified reference grammar, actual footnotes relationship and specials-1/0. It retains the exact B bookmark name around the current reference2, renumbers its paired bookmark ID and removes N from the note. Body ins2 and footnotes ins2 remain, four physical insertions total after Word coalescing. F287 explicitly permits coherent renumbering and N loss with intact physical B binding. O3 remains emitted provenance and never current lookup.

The exact-ID protocol correctly stops at this disposition boundary. Eleven later actions remain unvisited. INT adopts the independent factual classification without normalizing the graph into a pass, inventing N retention, selecting a refusal or changing the producer. The next bounded qualification is actual current public read/list and independent accept/reject on pristine copies of this saved output, with independently fixed current-ID destinations and all existing ownership, placement, sentinel and atomicity contracts. Its ordinary test carrier/protocol requires separate assessment and grant before execution. Optional original/edited endpoint Word controls remain separate from this preserved first branch. Q144, draft status, authentic donor/reference-only swap, other modes/selectors/consumers, schema and final gates remain open.


## Q-S961-INT-1352, F-X392 paired moved reference and ordinary note owner frontier

Actual F404 Source6 whole-donor Accept and Reject each pass the frozen whole hash, all three authorized raw XML hashes, typed relationship/note/reference setup and public8-revision admission, then refuse atomically with cannot remove the final paragraph mark. The original Word donor has note1 with deleted mark3/content4 and note2 with inserted mark8/content9, while their selected main references are carried by the paired move. Root adopts a concrete F392 design extension for this actual paired-move reference and ordinary note-owner composition, preserving F391 closed-owner authority and independent terminal protection. Establish exact selected reference/definition/source owner correspondence and immediate-current-state lifetime, both directions and partial-selection/unsafe controls before choosing any repair. Do not treat move metadata, unreferenced notes, author/date or a synthetic custody marker as sufficient authority. F404 renderer-only LOCAL may retain this observed distinct A8 frontier under its approved boundary. Full donor, Native/Word destinations and F392 remain incomplete. No Err counts as success. The existing S96.1 F-X392 story owns this finding.


## Q-S961-INT-1365, Separate the closed-note consumer readiness edge

The selected F392 sequence has a lifecycle cycle: Q144 needs a marker diagnostic before full producer approval, that diagnostic requires actual genuine donor consumption first, and the needed Q1352 consumer repair belongs to the same still-draft F392. Root adopts the bounded normal-workflow split into S96.1 F-X406, M, regression, with completed F404 renderer LOCAL and F391 closed-owner LOCAL prerequisites and no F392 dependency. Q1352 implementation ownership moves to F406 while its actual failures and historical attribution remain. F392 gains the F406 prerequisite and preserves every original acceptance row, mandatory new-after and repeated-reference behavior, Q144 choice and final rider. No partial draft implementation, prototype waiver, inferred provider completion or global hold is selected. Both providers need actual normal prefix recording before claim, and F406 must earn the full genuine eight-element donor LOCAL before diagnostic runtime. Independent full design review and normal lifecycle remain mandatory.


## Q-S961-INT-1416, dependency readiness must retain the adopted F406 edge

Independent marker diagnostic pass1 finds a stale statement that no formal provider is registered. Root adopts the exact one-paragraph protocol2 correction, independently confirmed sound by pass2. F406 completed local prefix is accepted at7f1b02d3 after integration5551f541 and actual256 tests with2 skipped. F287 remains a shared contract, and F392 remains draft and unclaimed with Q144 and all original acceptance and final debt open. This correction does not approve a product mechanism or runtime.

## Q-S961-INT-1420, endpoint protocol must reject intraparagraph reference displacement

Independent protocol pass2 finds that full paragraph text hashes and reference IDs cannot distinguish moving reference2 from its fixed scalar offset36 to offset0. Retain the historical Q1137 invariant and adopt explicit physical text-relative offset and qualified paragraph/run containment for both independently frozen constructed endpoints. Preserve Word numeric mapping as an observed association, without requiring harmless run segmentation to match. Require a healthy endpoint and an in-memory wrong-placement discriminator before later source authoring. Root prepares immutable protocol3 for different affected assessment. No product, Word or runtime credit follows this registration.


## Root adoption of precise marker-only diagnostic protocol

Different protocol pass3 reports0 defects,0 smells and0 nitpicks at38abd8bec791cf6057076c2f559b4be495e048a1306bd284f2fa4a320f355a28. Both healthy endpoints and an unchanged-text offset0 counterexample distinguish required reference placement, while harmless text-run segmentation remains admissible. Root adopts protocol3 manifest8b7db5b8 for the bounded diagnostic. The exact dedicated Word grant and pristine branch paths are sealed in the existing scratch execution packet, with actual installed16.115.2 build26112215 and first unexpected frontier stops. This is diagnostic evidence collection only. Native source/catalogue/runtime, Q144, full draft approval, producer choice and all original acceptance/final debt remain pending.


## Q-S961-INT-1422, marker-only candidate is refused by installed Word

Actual dedicated Word16.115.2 build26112215 refuses pristine139efbbb at ordinary opening and offers recovery. Root declines repair, dismisses subsequent opening errors and verifies no task document remains open. All input hashes remain exact and no output exists. Later save, reopen, Accept and Reject branches remain UNVISITED. Adopt this bounded failed diagnostic and reject any claim that these four added markers alone qualify Word admission. It does not prove a Native result or choose the next safe comparison mechanism. Q144, all four shapes, new-after, repeated references and final acceptance remain open. Different actual evidence assessment is required before changing the product choice.


## Q-S961-INT-1423, isolate revision identities in the next bounded diagnostic

Different actual Word evidence pass1 reports0 defects,0 smells and0 nitpicks with Root-observed UI provenance retained at154ec36284abb1f8744df49f399c2cfd48fbdafa4849581fcbf366cd022c5e44. Root adopts its bounded next preparation recommendation: retain the refused marker-only input and separately make its eight revision element IDs distinct1 through8, preserving ranges and all note/reference ownership. Require exact inverse/member checks and different source-independent data/protocol assessment before any further execution. Neither this preparation nor the prior refusal chooses the safe full comparison mechanism. Q144 and all original acceptance/final obligations remain pending.


## Q-S961-INT-1424, distinct-ID Word copies must use the new candidate

Root exact-copy preflight finds one stale working-copy instruction naming refused139efbbb despite the new distinct-ID candidate. Adopt the sole operand correction toa4e32992 in a preserved successor protocol before independent assessment. No package or source changes and no runtime occurred. Preserve the old candidate and prior refusal outcome as separate evidence.


## Q-S961-INT-1427, distinguish data packet membership from revision count

Different distinct-ID diagnostic pass1 reports0 defects,1 smell and0 nitpicks because the inherited Native data prerequisite still names eight members while the selected distinct-ID packet has seven. Root adopts the sole prerequisite correction in preserved protocol3 and explicitly labels the original eight-member marker packet historical. Eight physical revisions are still correct. All input packages, semantic endpoints and future actual runtime prerequisites remain unchanged. Obtain different affected assessment before any execution.


## Root adoption of the distinct-ID bounded diagnostic

Different affected protocol pass2 is0 defects,0 smells and0 nitpicks at478d603ebf4d8230ae67d8fced60df6107b594abf5717ada7e82b926aa5a6819. Root adopts exacta4e32992 candidate and protocol3 manifesta3c107d4 for separate dedicated Word diagnostic. A fresh version-only observation confirms16.115.2 build26112215, and exact pristine branch paths/grant are sealed before opening. Preserve the earlier139efbbb refusal separately. No Native execution, full design approval or final acceptance follows this bounded grant.


## Q-S961-INT-1430, distinct revision IDs are insufficient for Word admission

Actual dedicated Word16.115.2 build26112215 again refuses pristinea4e32992 and offers recovery. Root declines repair, dismisses opening errors and verifies no task file remains open. All input hashes stay exact and no output exists. Later save, reopen and All branches remain UNVISITED. Distinct revision IDs alone therefore do not qualify admission of this constructed shape. Preserve this bounded failure separately, obtain different factual assessment and reconsider the actual producer/owner grammar using fixed inputs and genuine Word evidence. Do not infer a Native outcome or recalibrate semantic destinations. Full draft/Q144 and original final obligations remain open.


## Q-S961-INT-1431, obtain a genuine Word comparison over the fixed pair

Different actual distinct-ID Word review reports0 defects,0 smells and0 nitpicks ate0654c3984c73e20074f73f78eb1ff682bc7aee7ab6ce7231fdb4f73da214a29, retaining Root-observed UI provenance. Root adopts its bounded recommendation to prepare a separately assessed native Word Compare experiment over immutable constructed original9899cf24 and edited602cf149. First qualify both baseline documents through ordinary Word opening without repair, so an invalid baseline cannot be mistaken for a comparison-producer defect. Preserve the fixed semantic endpoints and observe the actual pending representation rather than assuming move classification or element counts. A later exact path/version/action grant follows independent protocol closure. No source, Native, full mechanism approval or final gate is supplied by this preparation.


## Root approval of the bounded native Word Compare protocol

Different complete protocol review reports0 defects,0 smells and0 nitpicks at897562af46e456db3f6ad78c23388b611d645beaa936539d597c377670356b2f. Root adopts protocol8218d323 for stages A through C only: independent pristine baseline admission, observed supported Compare/defaults, and actual pending save/close/reopen. Fresh version-only observation confirms16.115.2 build26112215. The durable exact role paths and absent pending output are sealed before opening. Actual representation is observed and independently disposed before any separate All-action grant. Keep full F392 draft and Q144/final obligations open.


## Root disposition of actual native Word comparison production

Different production review reports0 defects,0 smells and0 nitpicks atf9a1703da54f465d7beb358979215d93551bf05d76b83319b6269b4aa6d2754e. Both ordinary baselines admit unchanged. Actual Word Compare with observed unchanged defaults creates saved/reopenable pendingd491421d/16006 bytes. Authorized raw3 show separate reference/normal owners1 and2, four main move revisions, two note revisions and four ranges. These are pending observations, without Source authority or an inferred exact-ID product contract. Root approves separately sealed pristine Word All-action copies under StageD and the fixed original/edited semantic endpoints. Actual numeric mappings are observed independently. Native consumers, full F392/Q144 and all original final obligations remain unperformed or pending.


## Root disposition of actual Word All endpoints

Different endpoint review reports0 defects,0 smells and0 nitpicks at1b6d9defed55a8afdc82e9d0a02338518ea3f95bb5ab8cfc666887d38e804c4e. Independent pristine Word pending copies receive document-wide Accept All and Reject All. Accepted7a50de89 matches fixed edited602c semantics, rejected699c4ef6 matches fixed original9899 semantics. Both save/reopen without repair, retain the fixed scalar36 qualified direct-run reference association, correct note/special/relationship roles and zero remaining modeled revisions or ranges. Actual Word reference/normal IDs are1 in both branches and are not a Native exact-identity contract. All inputs remain byte exact and every task document is closed. This qualifies only the bounded native Word counterpart and endpoints, not a library producer, Native consumer, Source authority, full F392/Q144 or final acceptance.


## Proposed Q144 next discriminator after actual Word Compare endpoints

NONAUTHORITATIVE normal factual proposal. This append does not approve full F392, select a shipping mechanism or grant a data/Word/Native operation. Root owns adoption after different independent review. Preserve the complete existing plan prefix, Q144 OPEN and every A1-A9, new-after, repeated-reference and final obligation.

### Actual evidence changes the question, not Native identity

The ordinary constructed original9899cf24 and edited602cf149 each admit in Word unchanged. Actual Word16.115.2 build26112215 Compare produces reopenable pendingd491421d with two physical main moveFrom and two moveTo revisions, separate pending main reference/normal owners1 and2, two note content revisions and four ranges. Independent production assessment f9a1703d authenticates these facts. Independent StageD assessment1b6d9def authenticates actual Word Accept7a50de89 and Reject699c4ef6 against the pre-fixed edited/original paragraph order, complete scalar hashes, scalar36/direct p/r reference placement and associated fixed normal note. Both Word endpoints serialize current owner1. The previous constructed marker-only139efbbb and distinct-IDa4e32992 refusals remain failures at their own epochs.

This proves a Word-owned representation and semantic settlement for this pair. It does not prove that a library may replace the original signed owner2 with Word's1, that separate temporary note owners are necessary, or which simultaneous representation difference caused either earlier refusal. Actual Word numerical rewrites are separate from the Native exact signed-ID destination contract. No hidden renumbering map, text-derived owner proof or Source lease follows.

Actual historical CLI56 operations and the four-case Native producer cohort remain separate source/artifact epochs. The latter's explicit four-case NATIVE1 handover records all current-at-that-epoch comparisons returning Ok with empty diagnostics and exact pending graphs, including same-owner2 movement. They qualify those reached internal producer facts, not Word safety or the latest canonical source by relabelling. New-after remains a mandatory successful positive. Swap remains the existing whole-paragraph constructed swap, not a fabricated reference-only donor.

### Existing ownership mechanisms do not authorize a shadow-owner shortcut

Current `comparison.rs:7384` compare_footnote_parts keys normal owners by actual signed ID. Common owner2 is compared in place at the common-owner loop near7504. Only actual removed/added owner sets enter its V1 producer near7530, with NoteTopology provenance set to that real owner ID at7553. `bind_note_reference_revisions` at7773 requires an actual directional ins/del reference owner, not a move wrapper, and splits real current reference runs before placing B. It cannot simply be called as an unchanged-owner move remapper.

`validate_footnote_custody` at5535 binds current B/reference/N and real physical owner, refuses multiple units for one physical owner and enforces complete selected work. `settle_footnote_custody` at6583 removes selected losing actual normal owners only when their real references are gone. It does not rename the surviving owner to NoteTopology.provenance. O is provenance, never current lookup or a restore-ID command. Existing legacy/N-lost rules do not supply authority from adjacency, equal note text or a count. A cloned shadow owner would need a newly designed reversible current-identity mechanism and full lifetime/selector compatibility. No such mechanism is selected or established here.

F391/F406 ordinary-owner proofs are also consumers of actual current physical reference/owner work, not factories that can authorize a new comparison layout. `ordinary_footnote_owners` at5768 and its lazy paired branch at5874 require real census and selected pair correspondence, then `ordinary_note_shape` at revision.rs2634 supplies the bounded note grammar. A successful consumer of an existing donor does not make a new producer safe. The new Word Compare six-revision input is not silently classified as the earlier eight-element tracked-cut/paste donor.

The producer's `MovePairs` at891 stores aligned optional revision IDs. `pair_moves` at896 pairs actual unmatched equal signatures and assigns a shared move ID. `compare_body_impl` at13252 consumes these pairs, including terminal paragraph handling at13540 and13655. `moved_paragraph` at14274 marks paragraph/content with that passed ID. Terminal, table and row publishers are distinct. No paired range/name or exact destination-remap contract can be inferred from one helper's name. `interleave_story_source` at14157 is still responsible for actual owner-frame and leaf publication placement.

### One next discriminator, same-owner delete/insert representation

Prepare ONE new immutable data-only partner from the already frozen refused distinct-IDa4e32992064d1934d90ca2e38e4020aae9edfe10c8c07e52e0857dbb2ed0ab11. Its purpose is to test whether ordinary tracked deletion/insertion can represent this relocation while preserving the single common normal owner2. This is not a chosen product fallback or a Source-producing prototype.

The coherent representation change is narrowly specified for this finite simple input: remove only its four move-specific range endpoints, change the actual source-arm moveFrom paragraph/content revisions to directional del, change the destination-arm moveTo revisions to ins, and give deleted actual text its existing delText lexical role. Keep all eight already distinct revision IDs1 through8, their actual metadata, paragraph order, scalar content, physical reference placement, both reference IDs2 and the single untracked normal definition2 unchanged. No note copy, note revision, note ID edit, target rewrite, custody marker or extra part is added. All non-main decompressed members and member order must stay exact. The actual whole container may change. A complete literal main inverse must recover the exacta4 predecessor, not a reserialized approximation.

This is one representation-class discriminator. It changes the complete move machinery coherently, rather than leaving orphan ranges or pretending that changing a tag alone produces valid deleted text. Existing production `deleted_body_content` at16278 and `inserted_body_content` at16294 dispatch to substantive `deleted_paragraph` at21876 and `inserted_paragraph` at21927. Those actual writers pair paragraph marks with tracked child emission. `tracked_paragraph_children` at revision.rs1368 and its deleted text handling at1565 name the qualified t/instrText to delText/delInstrText distinction. These source facts constrain the future finite data preparation. They are not an assertion that the full ordinary producer has run or that an arbitrary XML replacement is schema-qualified. The frozen fixture has no field instruction to rename. A differing actual inventory is a preparation stop, not permission to widen this recipe.

Before any package or runtime grant, a different data/protocol pass must authenticate the actual qualified node inventory, exact changed spans, full inverse, eight actual revisions, deleted text role, no remaining move ranges, unchanged note/reference graph and independent original/edited endpoint predicates. Do not write or run a modified comparison implementation in this phase. The existing failed a4 package and prior packets remain immutable.

After that separate assessment, the first actual operation is dedicated Word ordinary admission of a pristine new data candidate. Stop on repair/refusal, preserve the actual frontier and leave all later stages unvisited. If it opens, qualify pending save/close/reopen and independently assess its actual graph before granting pristine All actions. Word numerical rewrites remain separately observed. The pre-fixed original/edited semantic endpoints, scalar36 grammar and normal-note association cannot be recalibrated from the future result. Only after those facts should Root consider a corresponding current Native diagnostic protocol, whose exact signed output owner remains2 on both actions and whose operation must use the ordinary public reader/resolvers. No current Native carrier, compile or execution is granted here.

This discriminator isolates a viable no-owner-remap path more directly than repeating a generic move marker or ID experiment. Success would justify designing a bounded conservative delete/insert alternative with existing publishers, still requiring the complete contract below. Failure would exclude this exact simple partner, not prove that all repeated references or all movement must be refused. No other parallel Word/data variants or broad restart are recommended in this step.

### Precise remaining mechanism closure

A shipping fallback is NOT approved. Before selecting one, prove the actual eligible physical paragraph/reference domain from both input sources and alignment, without a raw text/id-count heuristic. Name the exact private operands and caller changes. `pair_moves` currently receives signatures and alignment rather than actual reference sites, so simply adding a contains-string check there is not a closed design. Preserve original held-owner refusal decisions and order: changing move pairing too early can change cannot-move into cannot-delete errors in compare_body_impl. Terminal paragraph, table/row, related-story, source-offset/leaf and opaque-wrapper behavior need their actual caller mapping before edits. Existing no-op/ignore/granularity and unsupported domains remain unchanged.

Native final verification remains strict: public compare staging at comparison.rs1149 retains timestamp/options/input preparation and old preflight order. `verify_footnote_destination` at7935 resolves real selected new IDs and compares exact part identity, normal owner tokens and retained records to each wanted destination. It must not normalize or omit a shadow owner to obtain success. The complete accepted/rejected package guard and current publication boundary remain. All/author/date/id selectors, complete versus partial work, repeated ordinary owners, held/fresh atomicity, save/reopen, second comparison and real Source/resource work still need discriminating tests. No new quota, parser, mode, public API or hidden persistent map is proposed.

The evidence does not yet justify a narrow atomic refusal either. Neither pending count2 nor one constructed Word refusal supplies its safe domain. A future refusal needs an exact source-qualified movement predicate, old-error placement and separately adopted compatibility decision that demonstrably preserves mandatory new-after and supported repeated references. Current native Compare success over a Word-owned representation does not establish a universal inability to compare this source shape. Prefer resolving the identity-preserving representation question before any restriction.

Root may adopt this bounded data-preparation recommendation after different review while leaving the full plan draft. No approval, claim, product edit, Source authority, actual new package, Word/Native execution, final gate or sprint completion follows this factual proposal.


## Root adoption of the bounded no-move data discriminator

Different factual next-discriminator contract pass1 reports0 defects,0 smells and0 nitpicks at675eaeb7a47956bd505593c4e934c672d1095e38a70496d16664628c34fd4968. Root adopts the finite data-only recommendation above, while every proposed shipping mechanism remains unselected. The full existing canonical prefix and subsequent endpoint disposition remain exact before this append. Normal scratch data authoring may prepare the one coherent del/ins partner and exact inverse, followed by different data/protocol assessment before any runtime grant. No Source, product implementation, Native carrier or full F392 approval follows. The plan remains draft and all original acceptance/final debt stays open.


## Q-S961-INT-1444, del ins pending graph is five paragraphs with tracked reference ancestry

Different data and protocol reviewf49b6994b0baf7a916554a7b5a82c565c64080179b59d24eb9b3129303954ca6 authenticates the candidate and its exact inverse, but identifies an incorrect four-paragraph pending protocol. Root adopts a protocol-only successor preserving all five pending paragraph scalar hashes and order, both physical reference2 occurrences at scalar36 and their actual qualified p/del/r and p/ins/r ancestry. Four-paragraph fixed Accept/Reject destinations remain separate. Preserve immutable candidate981414c5 and every byte edit/member/ID. No Word, All, Native or product grant follows from this correction. Different affected review precedes a separate exact-path pending admission execution grant, and actual pending save/reopen graph assessment precedes any All action.


## Q-S961-INT-1445, del ins candidate also refuses ordinary Word admission

Actual bounded pending-only execution2 on immutable981414c5 in Word16.115.2 build26112215 reaches unreadable-content recovery before opening. Root declines repair and dismisses both opening errors, ending at DocStage with no task document open. Working bytes remain exact and no saved output exists. Save/reopen, output graph, All and Native are unvisited. Preserve this independent finite candidate outcome separately from the successful genuine WordCompare and its endpoints. Root adopts different factual runtime disposition and ordinary grammar/provider assessment before any further diagnostic or producer selection. No unsupported causal explanation, owner renumbering, definition cloning, Source allowance, product edit or full F392 approval follows.


## Root Q1445 bounded alternate-anchor data preparation adoption

Different assessment39bee40230bc131665e3c9e900f25a69f74c30760808383c823ae0bf1cfcdf8f reaches zero defects, smells and nitpicks on proposed finite diagnostic50918991. Root adopts data-only preparation of pending amber, inserted cobalt, unchanged A/reference2, deleted cobalt, jade, using the exact baseline-derived source span recipe and inverse. One physical A reference and normal owner2 remain unchanged. Preserve the independently fixed original and edited endpoints. This tests a distinct representation from merely relabeling duplicated A move arms. Current alignment followed by pair_moves would still produce cobalt moves, and F294 delete-first compatibility remains binding. No current-producer claim, product change, full Q144 choice or generalized support for repeated or swapped multiple-note anchors follows. Actual data and a separately reviewed pending-only Word protocol must precede any exact-path runtime grant, and actual pending graph disposition precedes All.


## Q-S961-INT-1450, Native CLI help readiness must match each actual subcommand

Different bounded protocol review81b77f07ee0662c1d0cee6b7ea4473d099401ac8a3d499f80a6d923c012eda2c identifies a help expectation copied across distinct CLI variants. Root adopts a documentation and request-only successor: List requires its actual FILE and json surface only, while Accept and Reject require their actual FILE, output, json and existing selector options. Reconcile the caller map and repeated protocol expectation together. Preserve all three real help commands, actual exits, source/config/artifact binding,18 phase ordering, original5413 and fixed exact Native owner2 endpoints. No CLI option, source, parser, Native result or full producer choice changes. The first packet stays immutable and different affected review precedes any execution grant.


## Q-S961-INT-1454, compiler environment proof must cover the promised build inputs

Actual bounded Native CLI review5109b1027f7c70c2ea09c8fafaee0ab2c32b8c911bd1d9336fe8e4e1b149db54 corroborates18 command results and six exact Native2 graphs, but the capture omits promised RUSTUP_TOOLCHAIN, RUSTC and relevant profile/target/linker and inherited compiler ambient fields. Root adopts correcting the capture specification with explicit present-or-absent observations and a separate fresh owned replay epoch. Preserve the original actual results and limitation, not a retroactive claim that omitted variables were absent. Keep exact original5413, fixed endpoints, source355/config30, command semantics, Native2 and all held/cache/Source/full-producer limits unchanged. Different affected protocol/helper review precedes fresh build/readiness/consumer grants. No new product scope, source, environment-global setting or expected-outcome calibration is approved.


## Actual genuine two-note Word Compare and All endpoints

Root accepts the different bounded pending and All assessments at zero defects, smells and nitpicks. The genuine two-note swap Compare in Word16.115.2 build26112215 saved pending a66d51af with six paragraphs, three current normal definitions and actual move/range structure. Its representation is an observation, not a Native identity policy. The immutable A-C packet remains distinct from the subsequent D branches.

In the separately granted D session, actual document-wide Accept All Changes and Reject All Changes ran on separate pristine copies. All four fixed saved/reopened checker calls returned0. Accept reaches the frozen edited B then A destination with current Word owners1=B and2=A. Reject reaches the frozen original A then B destination with current owners1=A and2=B. Each has exactly two coherent normal owners and physical references at scalar36, the fixed distinct payload association, specials, internal footnotes edge, terminal section and zero tracked main/note residue. Both ordinary reopenings require no repair and preserve exact saved bytes. All task documents are closed.

The actual fourteen-payload D manifest is cb61a7cc2dfc563c894a2d38f189783a4651b8bde3c754d00a0c455e2bf4f122. Accept whole SHA9ac087184242f6de1bab25f9169f19511ba5308c6ef6f205c7c0f029e6dd4628 and Reject63bafc7bba98b0d67e3d68fcda8701a8d4156a4d3b99eb2e7335be3dfa82b5bb remain equal after their ordinary reopenings. UI provenance belongs to Root supported CUA observations, while the independent review authenticates reports and separately reads only permitted raw3 contents. No private author, account, license, docProps or settings values are used.

This settles the one genuine Word result's fixed endpoint question. It does not authorize Native definition cloning, renumbering, shadow-owner omission or relaxed exact2/3 verification. Full producer selection, actual crossing-reference support, four shapes, mandatory new-after, repeated references, selectors, source/work/held/cache/atomicity and all original final gates remain open. The plan remains draft and unclaimed.


## Root adoption of one current Native swap producer discriminator

Different bounded protocol pass1 reaches zero defects, smells and nitpicks for packet25db5d9f. Root adopts preparing one current-source public Native two-note swap producer observation, followed only after different actual graph assessment and a separate exact-hash grant by ordinary Word pending admission. The existing historical Native and CLI producers have different source epochs. The later CLI binary also differs by four source inputs, so use a fresh dedicated current CLI build rather than infer applicability. Preserve the exact original and edited3253-byte inputs, signed2/3, default Run and unchanged ignore/error policy.

The finite protocol retains actual compiler environment/config/source/artifact binding, scoped check/build, distinct compare/list readiness, one public compare and actual saved-output reopen/list with a pre-fixed physical graph. No four-case rerun, hand-edited variant, Native resolution campaign, identity normalization or count refusal is selected. A failure retains its first frontier and all unvisited tails. Future helper implementation needs different affected source assessment before any runtime grant. Conditional Word work is pending-only, preserves permitted raw3 privacy and closes task documents, with no All authorization.

This is bounded discrimination within the existing draft preparation stage. No shipping producer, Source authority, feature approval, claim, complete acceptance or final gate follows. The full four shapes, mandatory new-after, repeated/reference-only references and every existing original rider remain open.


## Q-S961-INT-1500, actual Cargo configuration boundaries need per-child reauthentication

Different helper source preflight finds applicable config/config.toml presence and resolved identity are observed only once per phase, while the deciding child and final guards cover only the separate355 source and30 manifest/toolchain rows. Root adopts reauthenticating the same complete candidate configuration boundary before and after each deciding child and at final qualification, compared with the qualified phase boundary. Preserve explicit absence, resolved identity and stopping before unsealed content reads. Keep the355/30 rosters unchanged and record these configuration observations separately. A bounded synthetic appearance control must prevent qualification when an absent candidate becomes present. No actual helper, config query, compiler or producer ran.

## Q-S961-INT-1501, strict pending graph parsing must observe comment and PI events

Different helper source preflight finds default ElementTree parsing drops XML comments and processing instructions before the fixed opaque structure checks. Root adopts preserving these events in the same actual parse and rejecting unpredicted comment or PI material under the existing fixed graph contract. Apply the same truthful parse policy to actual and independently fixed inputs without a second parser pass, output-derived expectation, weakened shape or new product policy. Freeze healthy and inserted-comment/PI controls before runtime. The helper is still unexecuted, so this is an oracle-source finding rather than a product output claim.

## Actual current Native swap producer and Word admission frontier

Fresh current-source CLI check/build, both help commands, the one public compare and pending reopen/list all completed successfully. Different Native runtime pass1 reports zero defects, smells and nitpicks. The immutable102-payload Native manifest is a13f6244511aa3e3a85cc8b60518ea74165635148ae24b3708880de41165bdcd. The exact signed2/3 pending is2500 bytes with SHA4fb2cafffcb4baafbf86b8d3ff310a5b407f0cdc9c8578e48855ae37fca32350. Its actual main-body reference sequence is2,3,2, retaining B and moving A under the binding delete-first alignment. All actual source/configuration/tool/input boundaries authenticate.

In the separately granted ordinary pending session, fresh Word16.115.2 build26112215 rejected the pristine exact working copy with unreadable content and offered recovery. Root clicked No, dismissed the two subsequent error dialogs and verified no task document or error remained open. No repair was accepted. SaveAs, reopen, AcceptAll and RejectAll remain unvisited. Both original Native pending and its working copy retain their exact hashes, the saved pending output is absent and all102 Native payloads still authenticate. The separate four-payload Word manifest is40179f744c53b19c7004f054b744987524bda00e6e9a3f6ed480952abb2283d2. Root observed the UI. Different assessment must qualify the retained record without pretending to independently replay that observation.

This establishes the actual current crossing producer's ordinary Word failure. It neither establishes universal exact-identity impossibility nor grants another hand-edited variant, output normalization or repaired-output acceptance. Q144 remains open for a complete producer or a specifically adopted bounded compatibility refusal, preserving mandatory new-after and genuinely supported repeated references. The viable single-note ref-stable candidate alone cannot close this crossing domain. F392 remains draft and unclaimed.

## Root selection of bounded atomic compatibility direction for Q144

Different bounded contract pass1 reports zero defects, smells and nitpicks ate9b65b95ddf1a3253ae421ee2e81e20e3ddcc2d1e7ac9d99cee10d10a4cb25ef. Root adopts proposal200e3f2e61f8a8a4963eb451950ce16cd18dd05e4c3a05a0d3770d923ebd3351 as the mechanism direction: refuse actual newly authored qualified move ancestry carrying an existing normal owner common to both prepared inputs. This is an explicit bounded compatibility decision after current Native Word failure, not a claim of universal impossibility. Counts, renumbering, cloned temporary owners, global recurrence changes and new Source authority remain excluded.

The exact proposed error is comparison cannot safely move an existing footnote reference. Place it after every old successful comparison/destination/error check and the existing projected no-op return, immediately before sole staged publication. Existing carried move ids do not trigger this operation-local new_ids predicate. Added-only and removed-only owners retain their existing V1 domain. Mandatory new-after and supported repeated references without new moves remain successful. Qualified physical ancestry must be observed from the actual parsed candidate rather than text, counts or an inferred owner. Relevant ignored-note behavior must retain original first errors and cannot authorize unsafe newly authored main-story moves.

This selects the bounded direction only. The complete concrete private signature, current caller census, exact ancestry handoff, operation-local work/lifetime, finite tests, shared Native/Python/CLI behavior, compatibility assessment and HLD contract still require a coherent amendment and different full design assessment before approval or source grant. The plan remains draft and unclaimed. All A1-A9, four shapes, actual successful-domain Word evidence, donor/selector/held/cache/atomicity and original final gates remain.
