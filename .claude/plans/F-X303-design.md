# F-X303, Reduce package open copies and XML capture allocations

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284

Canonical design approved by Root after semantic contract closure and actual independent source reviews. This supplies no claim, source lease, implementation or verification. Frozen nonauthoritative proposal inputs and SOURCE_PINS.json are retained under `.claude/scratch/S96.1-design-inputs/static-design-batch-b-1` at capture HEAD2c7b0057. Revalidate affected source against the eventual consumer Base, especially F-X285/F-X286 and F-X290 integration, before claim and affected execution.

Q-S961-03 keeps all 26 stories in S96.1. This overrides F284's earlier capacity deferrals, not its source-fact caveats. Q-S961-04 retains the original four TOC sources and their missing proof. Q-S961-05 requires F286 repair before close, with no new carry. None approves a public API, profile, feature or output delta. Focused real work-count and functional diagnostics may coexist with other builds. Every qualifying elapsed/RSS observation runs once in the consolidated final campaign with authenticated ordinary artifacts, original cohorts/orders/thresholds and fresh host admission. No private size, counter or loaded-host observation is a timing pass.

## Problem

oxml-opc/src/package.rs147 starts each expanded entry at Vec::new and at256-278 copies ordinary payloads into Arc while raw_parts still owns its buffers. raw_xml.rs206-268 makes owned event copies immediately before writing. These are real overlapping allocations, not a proved2x RSS effect. get_attr at xml.rs460 is a public Option<String> API returning raw, unescaped UTF-8. Native serialization_proof remains actual Source authority, so equal block bytes do not justify deleting it.

## Spec reference

- docs/hld/04-opc-and-packaging.md, The package and Producer read and writer authority.
- docs/hld/03-architecture.md, neutral foundation ownership.
- docs/hld/12-testing-strategy.md, archive and bounded work controls.
- F284 F303 disposition and seven-story source facts F303-1 to3.

## Approach

First isolate two neutral repairs. Finish all existing content-type and relationship parsing in the current deterministic order, then consume raw_parts by value and move each surviving Vec into Arc::new. Keep metadata source bytes that are actually needed by their existing owner, with no ordinary payload clone. Preserve duplicate normalized identity, UTF-16 handling, XML character validation and CRC/expansion errors before publication.

Reserve only a safe initial capacity after the current declared-size checks: min(declared size, remaining admitted expansion limit,64KiB), with checked usize conversion. If the optional fallible reserve fails, omit the hint and continue the existing bounded read rather than introducing a new error. The real read/allocator policy stays authoritative. A huge lying header must not trigger a huge allocation before the real bounded read. Reserve is an optional capacity hint, not new source credit or resource admission.

In capture_element_in, write each currently borrowed quick-xml event directly before buffer.clear. Preserve event kind, quote/entity bytes, source-position transcript and identical EOF/errors. Initialize capacity from the actual opening tag length only, checked, with growth unchanged. Never pre-scan the whole fragment merely to size it. All Text/CDATA/GeneralRef/comment/PI paths need exact old/fixed comparisons.

Keep get_attr's public signature and raw-value/first-local-match/flatten-invalid-attribute behavior unchanged. Borrowed attribute consumption may be used only inside existing callers that do not store the value, with no new public lifetime API in this initial repair. Owned model fields still own strings. The proposed lazy deletion of serialization_proof is explicitly unselected: retain the existing complete proof and missing-proof fallback. This disposes unsafe micro-proposals without archiving F303 or silently weakening its Source contract. No dependency/module/type redesign.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| OPC open | OpcPackage::from_reader_with_limits<R: Read+Seek>(R, PackageReadLimits) -> Result<Self> | Existing read limits/CRC/name/metadata order | Read, failure, cloned package, write/reread |
| Capture | capture_element and capture_element_with_source_ranges | Same live input offsets and borrowed event emission | Direct/raw/opaque capture and owner reuse |
| Attribute | get_attr(&BytesStart, &[u8]) -> Option<String> | Signature/raw escapes/first match unchanged | Imported aliases, invalid UTF8, modeled assignment |
| Facades | Word/PPT open/from_bytes through OPC | Same eager validation and published errors | Native, installed binding, CLI, reopen |
| Source proof | Native serialized_main_part and kept_main_part | Full current serialization_proof remains mandatory | Open, model edit, missing proof, clone/read |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Size limit | Advertised usize-overflow or u64::MAX never allocates that amount. Actual read limit still detects +1 byte | package.rs117-198 | A303-1/2 |
| Raw XML | Same bytes and copy ranges for all event variants and inherited namespaces | raw_xml.rs12/21/206 | A303-3 |
| Public API | No field/signature/lifetime/error-channel change | package.rs69, xml.rs460 | A303-4 |
| Authority | No stale/proofless block becomes trusted because copied bytes equal | Native current-source writers | A303-5 |

## Dependency readiness

F-X284 is actually done at its integrated local provider checkpoint f04357ff, with the complete reviewed ranking and final rider debt preserved. Approval alone is not implementation readiness. Shared owners must acknowledge the final canonical contracts. F285/F286 memory/Source protocols and F291/F294 comparison ownership are not replaced. No new formal dependency is silently added by a shared file or final evidence requirement.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|
| A303-1 | 0/1/many large nonmetadata parts | Move exact buffers once after semantic checks, no second payload allocation, full package equal | OPC + facades | fx303_moves_open_payloads_after_validation | Full archives and measured memory union |
| A303-2 | False huge/undersized header, CRC, duplicate alias, part/aggregate limit | Exact old first errors and bounded reserve | OPC Native/bindings/CLI | fx303_capacity_hint_does_not_admit_header | Archive negative/resource union |
| A303-3 | Text/CDATA/entities/nesting/BOM/source ranges | Exact emitted capture and transcript/error | Shared raw capture consumers | fx303_borrowed_events_keep_capture_transcript | Both format roundtrip/schema union |
| A303-4 | Raw attribute escapes/invalid duplicate/foreign alias | Existing getter types/values and opaque retention | Public helper/model readers | fx303_attributes_remain_raw_owned_contract | Semver/installed typing/publication inventory |
| A303-5 | Missing or stale serialization proof | Existing full fallback/refusal and actual reads remain | Word source/Field | Existing source-proof controls | F286 ordinary/private equivalence union |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Capacity | valid small vs lying huge declaration | Same read/refusal, initial reserve capped | Trusting entry.size as allocation authority |
| Owned source | moved payload Arc clone then actual edit | Original held bytes unchanged and full reopen | Moving while metadata still borrows buffer |
| Capture | namespaces + CDATA/GeneralRef + multibyte text | Same input/output physical offsets | Incorrect into_owned removal/lifetime |
| Proof absent | matching block bytes, missing proof | Full existing source route | Byte equality minted as new authority |

## Rejected alternatives

- Whole archive preload changes I/O/error/resource order.
- Unbounded advertised-size reserve is not safe.
- Public get_attr return-type change is unnecessary for these two repairs.
- Dropping serialization_proof based on block equality is unproved and unselected.

## Test plan

**Test gate, verbatim**: regression with the hash harness unchanged.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local | Count/regression | Existing package.rs/raw_xml.rs modules, fx303 controls | Old actual payload-copy/event-owned work RED after successful exact semantics |
| Local | Public | Existing Native integration, test_core.py, PPT documented examples and CLI | Same open/read/refusal/byte paths |
| Final | Integrated | Original archive corpus, schema, source/Field and package checks | Real baseline/current ownership and error equivalence |
| Final | Memory | F286 calibrated equivalent states/history, consolidated source | No inference from retained fields or size_of |

Use existing test modules and integration entrypoints. No extra test binary, binary fixture, worker-wide suite or per-story external oracle campaign. Deterministic work controls count actual completed scans, copies, decodes or jobs, not constant function-entry tokens. A source compile failure is not semantic RED. Public success and full semantic checks precede the intended old-source work failure. Final measurements preserve each original ordinary baseline and full public boundary.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/04-opc-and-packaging.md
- docs/hld/12-testing-strategy.md

## Risk routing

Parser/serializer, neutral dependency boundary, performance/memory and shared-consumer rows apply. Final complete ZIP input semantics and source transcript, Native/binding/CLI, package/wasm/strict semver riders are retained. The64KiB reserve hint is a proposed internal allocation policy, not a new input limit or timing threshold.

## Hash harness

All49 hash keys and7 pixels unchanged. Also require exact full inflated member bytes and capture bytes, since the harness samples only selected parts. No advertised2x peak-memory claim or changed decompression policy.

## Implementation checklist

- [x] Root reconciled the selected source contract and answered design decisions. Actual implementation and final qualification are still pending.
- [x] Revalidate source pins, actual dependencies and shared file leases before claim.
- [x] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair.
- [x] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [x] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately.
- [x] Update exactly the HLD worklist, then obtain an actual independent microscope.
- [x] Bind applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

## Contract closure

No public operation is inferred from a similar name. Every changed producer is mapped below to its actual consumer and observable failure/positive controls. Unknown optional proof declines to the existing complete path. A prefix or cache hit never supplies missing Source, Field or resource authority. No method, budget or threshold is implicitly changed by this proposal. Old reported times, estimated memory multiples and stale target sizes remain external claims, not current evidence. Unresolved rows below block approval where marked.

## Open questions

None. Engineering assumptions above are proposed for Root technical review, not separate user policy decisions.


## Attribute consumer closure trigger

Root's source-only check in
`.claude/scratch/S96.1-design-inputs/f-x303/attribute-consumer-source-fact-1`
confirms that get_attr remains the public owned-string helper at
crates/oxml-core/src/xml.rs:460. Its only own-crate callers are tests at510-512.
A private helper restricted to that crate therefore does not by itself remove
shipping caller allocations in sibling crates. This required concrete borrowed-value consumers and their exact
callable/lifetime/raw-value contract. The selected existing-helper adaptation
below closes that gap. The additive public helper remains unselected. Existing public get_attr behavior must stay unchanged, including
first local-name match, invalid-attribute flattening, raw escapes and UTF8
failure. This is technical closure, not a new user policy question.
The buffer-move/capture directions cannot silently complete this registered
attribute subgoal. No implementation, allocation count or performance gain
follows from the source check.


## Selected attribute and ownership contract

Root selects the no-public-addition candidate in
`.claude/scratch/S96.1-design-inputs/f-x303/attribute-contract-closure-1`.
REPORT SHA256 is
`26083811d03dcee4b09de77ec12fac1af9b311b4b9ffb4d3c4590c4f99b11b6b`.
Actual independent affected review
`.claude/reviews/F-X303-attribute-contract-pass-1.md` reports0defects
and0smells for that successor. It gives no new independent credit to its
reviewer's original batch B draft. The earlier independent batch B review
remains separate applicable input for the initial package/capture design.

The exact selected helpers are existing oxml-drawing effect::optional_parse
and line::required_parse, with their existing generic signatures and actual
i64/i32 clients. Retain the matched Attribute locally. Preserve attributes,
flatten, first local-name find, THEN selected-value UTF8 validation and the same
immediate FromStr parse. Own the identical invalid-value error String only on
error. Optional absent/invalid-UTF8 remains None, required remains the same
MissingAttribute, and d precedes sp. No entity decoding, later-match selection,
strict iterator upgrade, public lifetime function or persistent borrow is added.
Actual Word/PPT theme consumers are named in the authenticated report. Existing
owned get_attr and exact-name/decoded helpers remain unchanged. The earlier
shipping-consumer gap is closed by these two real sibling helpers.

For buffer movement, retain actual content-type and relationship parsing,
including the existing content-types source reconstruction. Materialize the
necessary owned metadata source before consuming raw_parts, then move ordinary
Vec payloads into Arc without copying them. Do not omit a parser, retain a borrow
into the consumed map or change source validation/error order. Optional capacity
is min(declared size, admitted remaining expansion,64KiB), checked and fallible.
A declined hint resumes the unchanged bounded read, not a new refusal.

For capture, the locked0.41 Writer consumes Event values synchronously.
Borrow/reborrow the existing event through the write and drop it before
buffer.clear. Keep actual range recording, nesting/name tracking, all event
kinds, Eof partial-result policy and existing errors/order. The opening-tag
capacity hint is checked and uses that tag only, with no extra scan. No new raw
XML acceptance, source receipt, namespace rule or child-order change is made.
Actual borrow checking and full byte/range/error regression remain execution
requirements. No code or parser was run to establish those outcomes here.

## Semantic design approval, 2026-11-10

Codex completed /design validation and semantic closure against the story's
unchanged size/dependency/test gate, current OPC/raw capture/numeric helper
source and locked quick-xml0.41 primary APIs. Public signatures, defaults,
error channels, numeric parsing and publication remain unchanged. New units,
rounding and XML placement rules are inapplicable because this preserves
existing values, events and validators. Unknown raw data remains exact.
The caller/lifetime gap above is closed without a public API choice.
All five acceptance rows have discriminating local tests and named final
archive/source/ownership/hash/typing/WASM/memory/public-consumer debt.
No unanswered material product question affects this finite design.

F284 is actually completed. All original final protocols and F286 failure
receipts remain. This is DESIGN approval only, with BACKLOG/CURRENT still
pending and unclaimed. The remaining new designs need technical closure before a new
implementation wave. The seven policy decisions are now answered. No source commit, worker claim,
feature completion, numerical/ordinary/private/native qualification or sprint
closure follows. Source pins and current instructions must be acknowledged
again before an actual future claim. The additive public Cow alternative and
lazy removal of serialization_proof remain unselected. Preserve actual full
source proof, rather than claiming those unsafe alternatives implemented.

## Local implementation checkpoint

The reviewed neutral repair is implemented. Four actual predecessor controls
completed semantics before failing the intended copy predicates. Five repaired
lower controls, public Native Word/PPT/CLI and fresh installed Python controls,
and three existing missing/stale/source-writer proof controls pass. Actual
source-bound dev artifacts, RECORD/import, all-target compiler checks, release
OPC test compilation, formatting and changed-crate strict lint evidence are
retained under `/private/tmp/rdocx-s961-f303-implementation-1`.

Independent full microscope pass1 found two test-only defects. Separate
remediation and affected pass2 closed both with zero defects and zero smells.
The original failed lint, test-source findings and controller findings remain
recorded. Public controller custody corrections have their own clean affected
review. No source, Field, resource or error proof is removed.

- [ ] Run the final integrated full archive/XML/schema/source/Field and both-format suites.
- [ ] Qualify optimized installed typing, semver, WASM, package/hash/pixels and composed memory/history/calibration/numerical protocols.

These are explicit final sprint debts. The plan stays approved, the feature
stays in-progress and no delivery ledger or final acceptance is written here.
The separate F-X286 checked-Related dispatch and F-X302 diagnostic amendments
are acknowledged as pending composition. They do not alter this repair's
selected lower ownership, consumers or preserved Source contract.
