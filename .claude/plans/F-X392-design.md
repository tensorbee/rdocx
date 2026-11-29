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
