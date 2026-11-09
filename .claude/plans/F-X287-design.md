# F-X287, Repair note comparison after Word-save normalization

**Status**: approved
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X272a
**Test gate**: differential

Prepared read-only from source M `eb980e94c8ae1f8b42612f918482bc627e0141a0`. This canonical revised draft is adopted for technical closure, not implementation or completion. Q-S961-02 is answered and its narrow legacy amendment is operative. The concrete future-output format below incorporates actual A/B/C producer facts while keeping product implementation and all named final qualification pending. No original failed outcome becomes PASS.

## Problem

Actual Word16.114.4(26110224) moved a body custody pair into the inserted middle paragraph and dropped its note counterpart. The exact native middle save opens/lists/no-op serializes, but Accept All, Reject All and unrelated payment comparison refuse. Current `note_markers` requires B directly under its paragraph and raises `body custody pair is inside a revision` at `crates/rdocx/src/comparison.rs:4633-4645`. The two affected mixed saves additionally refuse rejection of B at `crates/rdocx/src/revision.rs:2718`. Resolving A first on the fully pending input succeeds but drops all custody markers while B revisions remain. Raw evidence is in the native input/evidence table below.

The current persisted legacy payload is insufficient to reconstruct a lost note association. `NoteMarker` at `comparison.rs:4473` and decoder `note_marker_name` at4498 hold a token and original/edited PART-presence bits, not original definition presence. Without N, `validate_footnote_custody` explicitly assigns `owner=None` at4805. Same author/time, adjacency, a unique current reference target and a wholly inserted current paragraph do not prove that the definition itself was absent at baseline. The proposed pre-existing unused-note near-twin challenges that inference, but its independent admission remains a design proof obligation. `.claude/scratch/S96.1-design-inputs/notes/LEGACY_AMBIGUITY_WITNESS.json` separates actual bytes/observations from the unexecuted alternate-history reasoning.

## Spec reference

- `docs/hld/03-architecture.md`, comparison physical ownership, custody units, open/completed lifetime and current Word-save boundary at1571-1620.
- `docs/hld/04-opc-and-packaging.md`, original XML/namespace preservation, note part relationships, selected closure cleanup and atomic package publication.
- `docs/hld/10-bindings-spec.md`, normal-footnote comparison/resolution at3025-3070, actual-current-ID selection and orphan-B no-inference rule.
- `docs/hld/12-testing-strategy.md`, explicit note-save release exception at5 and external oracle/source custody.
- `docs/hld/14-development-backlog.md:9072-9082`, F-X287 sizeL, dependency F-X272a and differential gate.
- `.claude/plans/F-X272a-design.md`, original45A rows476-520,14G rows623-636, Q-A430-29 at84-110 and independent Q-A430-28 at178-201. Original rows are preserved verbatim in the literal crosswalk embedded below. Historical status cells are not current passes.

## Approach

### A. Missing legacy association stays explicit

Do not simply remove the body-inside-revision guard, infer a lost owner from a following reference, assign orphan B an owner using author/date/id coincidence, delete native markers to make comparison pass, or special-case the final-paragraph error as success. Legacy inputs with intact positively validated B/N keep their current behavior. A legacy orphan B keeps `owner=None` and ordinary revisions keep actual ordinary selectors under Q29. Unsupported legacy destructive resolution remains staged atomic refusal.

The authenticated old native input does not acquire a new baseline bit when the library is upgraded. Full successful legacy Reject is therefore not proved by this proposal. The user explicitly amended that old-input destructive-success requirement through Q-S961-02. The new-output proof and qualification remain required. No original failure becomes PASS.

### B. Concrete proposed V1 format for NEW comparison outputs

Select for design review a versioned standard-bookmark name AND a physical reference-enclosing B interval. The name alone never establishes ownership. No public API, custom part, new source file, cache, trait or module is added.

```text
_rdocxCmpN1F<token>P<po><pe>D<do><de>O<owner8><B|N>
```

The existing legacy reader remains separate. Token is canonical decimal0..999999999 and never an ID selector or chronology. P retains actual transaction-local original/edited PART-presence bits. D records actual prepared original/edited normal-DEFINITION presence,01 for addition or10 for removal. Common-owner text/reference changes do not acquire a fresh absent-baseline assertion. D00/11 are not fresh V1 topology emissions. O is exactly8uppercasehex two's-complement emitted i32 normal-owner provenance. O is NEVER a current-owner lookup or selector after Word normalization. Actual B/N payloads must match token/P/D/O when N survives. The maximal name `_rdocxCmpN1F999999999P11D01O80000000B` is37ASCII characters. Actual A/B/C used token5 and a29character V1 name. Maximum-name native qualification remains pending, not claimed from arithmetic.

A new B's actual matching bookmark start/end encloses exactly one reference-only Word run. The run may retain its original rPr, namespace declarations and opaque run attributes. It contains exactly one qualified footnoteReference and no visible text, other reference, drawing, field or unrelated child payload. Write both endpoints inside the actual admitted reference insertion/deletion wrapper around that run, matching the SDK/native-proven A/B/C placement. Do not publish a pair spanning owners, paragraphs or unrelated payload. The actual XML reader follows admitted modeled paragraph/revision paths and matches endpoints by qualified names and pair IDs, not prefix spelling or sibling adjacency. One empty N pair remains in the first actual normal-note paragraph under the existing admitted path. N may disappear after Word save. A collapsed B with N lost is not positive owner evidence.

`FootnoteReferenceSite` at comparison.rs4210 already records the actual reference run/paragraph/revision. Extend its transient physical inventory with the exact reference-element span when needed. If an existing supported reference shares a run with text or other children, isolate its actual reference into a run at the same position before writing the V1 interval. Preserve the original properties, run attributes, namespace closure and all other children in source order. Do not move text into custody or broaden generic source admission. Record this intentional writer split and prove its mixed-run discriminator in the existing carriers. It must not introduce a different visible text/revision result or skip any required source reader.

Proposed private representation uses the two real formats, for example `NoteMarkerVersion::Legacy` and `V1 { definition_original, definition_edited, emitted_owner }`. Existing NoteMarker at4473 retains separate start/end spans and a payload interval. A whole interval is not removable metadata. Proposed private seams, not existing functions or public additions:

```rust
fn note_marker_name(name: &str) -> Option<DecodedNoteMarker>;
fn bind_versioned_note_marker(
    document: &Document,
    marker: &NoteMarker,
    sites: &[FootnoteReferenceSite],
    part: &FootnotePart,
) -> Result<Option<i32>>;
fn footnote_work_pending(document: &Document) -> Result<bool>;
```

DecodedNoteMarker is a small private payload, not a replacement model. Existing `note_bookmark` at comparison.rs5423 and `bind_note_reference_revisions` at5876 need separately placeable boundaries. Existing `note_markers` at4523 and `validate_footnote_custody` at4738 perform the actual reads. Unknown/prefix-only/opaque names retain established preservation rules. Positively decoded known-format markers in an admitted role with invalid pairing or inconsistent payload refuse. Version does not authorize interpreting arbitrary foreign XML as custody.

Positive current-owner predicate:

1. Decode exact V1 and qualify one matching start/end pair, unique name/part-local pair ID, ordered admitted same-parent reference-wrapper interval. Validate names/namespaces/attributes and actual relationship owner. Refuse duplicate/missing/reversed endpoints, overlapping V1 live payload intervals, multiple current targets, another custody endpoint in payload, or any unsupported path. Preserve unrelated ordinary bookmarks and opaque neighbors under existing policy.
2. The payload contains exactly one actual admitted reference-only run and one qualified footnoteReference. Its CURRENT id resolves through the actual footnotes relationship to exactly one omitted-type or explicit-normal definition. No normal-ID sign assumption, adjacency, author/date, token, O, or nearest-reference inference participates. O9 can legitimately identify emitted provenance while the enclosed current target is2, as actual C demonstrates.
3. If N survives, it must name the actual same physical normal definition and agree fully with B's version/token/P/D/O. N without B remains inconsistent. No two live units may bind the same physical definition. Full actual owner and reference coherence remains mandatory when N is absent.
4. Inventory EVERY admitted current reference to that bound normal owner, even outside B's interval, through footnote_reference_sites4219. A single interval identifies one target, not a separate unit per reference. All actual note/reference revisions supply direction, actual ID/author/date/all selection and partial-selection refusal. Mixed directions, unqualified required elements and contradictory graph facts refuse as before. Token/current revision-ID coincidence has no special treatment.
5. To remove a whole definition before generic rendering, require the explicit destination-absent D bit, coherent full selection, positive current owner and a staged result with no live reference to that owner. Use remove_selected_footnote_definitions4913 and existing publication/relationship cleanup, preserving normal/special/unowned content and part/settings predicates. Ordinary final-paragraph editing guards remain. D is not inferred from wholly inserted-looking content.
6. If B collapses and N is gone, retain ownerNone. Safe reads/Accept/unrelated comparison remain subject to existing checks, while destructive operations needing that proof refuse atomically under the approved boundary. Do not reassign a tombstone after its reference is removed.

This imported provenance convention is not cryptographic history authentication. Structurally inconsistent forgery controls refuse. A fully consistent false D assertion and correctly retargeted interval cannot be distinguished from identical valid bytes without separate trusted history. Do not claim rejection of that undetectable historical lie. The required producer control is a valid originally unused retained normal definition: actual before/after inventories must not emit D01 for it, even if its current content/reference is inserted. This prevents the old whole-insertion heuristic without inventing historical proof.

### B1. Actual producer facts, not product proof

Actual Root CUA Word16.114.4(26110224) opened/saved the bounded A/B/C inputs. Full source/output hashes, expanded XML and raw SDK results are in the authenticated preparation packet `.claude/scratch/S96.1-design-inputs/notes/native-carrier-facts-1/` and its distinct A/B/C seals. Root retained this actual packet and the completed CUA action receipt before adoption.

| Case | Exact output SHA256 | Observed fact |
|---|---|---|
| A, legacy name/nonempty interval |794a4c435ca5df8fd0df57b06afc97bad06c57ffebf1114509fd174f9fb91a14| Nonempty42byte B interval encloses actual reference2 inside insertion1, N lost. Name preserved. |
| B, V1 P11D01/O2 |0de5a49f0c8aba19780b5bdd5a6a2a5b3e5423a45ba4c902dd06e34ef4b4d04d| Same interval and current target2, exact29character V1 name preserved, N lost. |
| C, injective prepared owner9 variant |dcdb7acc7c78ab418eeaf46d9df72c9be25c535b1c3d1b584831261bf9fbbea4| Input reference/normal9 becomes current2, exact O00000009B remains, interval uniquely encloses current2 and N is lost. O is demonstrably not lookup authority. |

Every actual source remained unchanged. These NEW outputs each received existing authenticated SDK3.0.1 Office2019/Office2021 validation once/view with MaxErrors0, all0errors/0exceptions/unchanged hashes. Actual old PRE shapes were empty before Word as well as afterward, so the new interval is a genuinely different measured factor, not a renamed retry. Word adds specials-1/0 and merges body revision wrappers without changing visible text atoms. Those are vendor observations, not required library destination bytes. A/B/C are manually prepared design-fact carrier variants, not outputs of an implemented new comparison producer or successful public resolver. The initial preparation assertion failures and cancelled C Open picker remain in their raw receipts. No implementation, final native family result or format approval follows from these facts.

### C. Independent pending-work lifetime repair

Current `settle_footnote_custody` returns early at4979 when its supplied custody units have no revision metadata, computes pending only from those units at5014-5016, then retires all supplied token markers at5023-5026. Orphan B contributes no revisions because owner is None. `retire_note_markers` at5032 removes token-matching B/N spans and has no independent pending scan. `retire_completed_footnote_inputs` at5408 also decides from custody units alone after its part-XML comparison.

Propose one transient per-call pending-note-work observation from actual admitted normal-note revisions and actual reference-wrapper revisions, alongside existing positively bound custody units. A possible new helper name is `footnote_work_pending(&Document) -> Result<bool>`. This is PROPOSED only, not an existing helper. Reuse `FootnotePart::of` at4056, normal-owner inventory, `footnote_reference_sites` at4219 and `XmlTree::qualify_note_revisions` at revision.rs1468. Exclude specials, foreign/opaque revision lookalikes and unrelated body revisions. No association to an orphan token is created.

Compute the before fact from the real prepared source and the after fact from the real candidate after selected rendering. While admitted note work remains, retain open-part/tombstone markers without binding them to an owner. When a previously open part actually settles, retire its recognized library markers exactly once. A part already completed on entry keeps untouched imported completed markers under the existing A430-41 rules, and retires them only on the established affected-owner/part mutation route. A non-footnote body revision cannot keep markers indefinitely. A marker-only/zero-work settled part must not be repeatedly treated as open. The early-return case, later second author, partial ordinary selectors, no-op and reopen all need discriminators. Existing part-presence votes and unowned-content predicate remain unchanged.

This fixes a marker-lifetime defect independently of destructive orphan-owner inference. It does not by itself make B rejection possible or discharge the two native families. A safe refusal may still leave markers pending, which is retention rather than a leak. Claim full completion only when approved family requirements are actually met.

For V1 retirement, remove only each bookmark start/end element, never the enclosed reference payload. `retire_note_markers`5032 currently drains marker.span and must be made format-aware. `rewrite_note_marker_pair`5227 must rewrite only its own endpoints, preserving any unrelated nested ordinary markup. When selected rendering removes a bound reference, surviving empty endpoints may become a retained tombstone while other admitted work remains. They retain P votes without acquiring another owner. The endpoint-loss/collapse transition and both author orders require actual local and final mixed-family proof. A/B/C establish pending preservation only, not settlement lifetime.

### D. Candidate alternative not selected

A durable package-local provenance part could carry longer owner/baseline data, but creates a new part/relationship/content-type lifecycle, orphan/cycle cleanup, resource bounds and Word retention obligation. Do not silently reuse comment-comparison metadata or assume Word preserves it. It is not the preferred small alternative and has no approval. If the bookmark candidate cannot prove its physical binding after native normalization, stop at that exact fact rather than introducing a general metadata redesign.

## Consumer map

| Rule | Existing entry points/output | Shared provider/caller policy | Lifecycle comparison |
|---|---|---|---|
| Compare and emit topology custody | Native compare/compare_with_options, comparison.rs1117/1127.  Python document.rs14939.  CLI commands.rs1990 | Same note preparation at1139-1141, existing options/ignores and comparison postconditions | Original/edited source, pending output, save/reopen, native save, unrelated comparison |
| All/author/date/id resolution | Native revision.rs420-457 through resolve_revisions_with_note_publication479 | Actual RevisionScope metadata, never token selection. Existing count/error/atomic staged semantics | Before, successful first action, held/fresh, reopened, second action |
| Python mutation | document.rs17019-17074 counted_mutation | Same native candidate and real return count, RdocxError on refusal | Complete serialized bytes, document serial/caches, held paragraph/run/note and fresh views |
| CLI revision resolution | commands.rs1814 | Existing selector validation and native methods, save only after success | Actual file output/published absence on refusal, native/Python/CLI same destination |
| Read/list/no-op | Existing story_revisions/Python revisions/CLI listing | Every actual admitted revision element listed separately, no opaque fake counts | Exact input member retention, same actual IDs after reopen |
| Part cleanup | Existing remove_selected_footnote_definitions, settle_footnote_custody and note relationship/settings cleanup | Actual target part, normal/special/unowned inventories, no synthetic specials | Kept/removed owner and relationship/override/settings, shared targets retained |

## Behavior contracts and evidence

No new public surface. Native signatures remain `accept_all/reject_all(&mut self) -> Result<usize>`, `accept_revisions_by_author/reject_revisions_by_author(&mut self, author: &str) -> Result<usize>`, date-range methods with `start: &str, end: &str`, and id methods with `id: i32`. Existing `compare_with_options(&mut self, edited: &Document, author: &str, timestamp: &str, options: &ComparisonOptions) -> Result<Vec<ComparisonDiagnostic>>` remains. Python preserves the existing `int` returns, author arguments and keyword-only start/end date arguments. No new `None`, empty/default or token selector is introduced. CLI selector conflict checks, output/error policy and count vocabulary remain.

| Placement/state | Required behavior | Source/evidence |
|---|---|---|
| Legacy intact B/N | Existing pair/name/token/bits/normal-owner/reference coherence and complete-unit selection unchanged | comparison.rs4523,4738. Original A430-33/34/37 |
| Legacy missing N | No inferred owner, no destructive retirement based on same author/time/id/adjacency | comparison.rs4805.  Q29. Ambiguity witness |
| New versioned B/N | Explicit D from real before/after source, nonempty exact-reference B, global closure and N coherence. P votes unchanged. | Concrete proposed B/B1 above. A/B/C establish bounded carrier facts only. Product/max37/mixed/selector proof pending |
| Invalid or opaque lookalike | Preserve ordinary opaque/unknown source. Retain existing positively decoded inconsistency refusal and first-cause errors | Existing XmlTree/admitted-story grammar and original invalid controls |
| Failed operation after earlier success | Entire immediate pre-action state unchanged, earlier success remains committed | Native mixed FAILED_ACTION_ATOMICITY.json,12actual failed action occurrences |
| Final paragraph mark | Genuine retained-owner merge/final-mark safety remains. Only separately proven definition retirement precedes generic renderer | revision.rs2718. comparison.rs4913 |
| Part settles | No leaked library markers, preserved imported completed-marker policy, no dangling special/settings edges or accidental removal of unowned content | original A430-23..45 and G07/G11/G12/G14 |

## Dependency readiness

F-X272a is completed in the current canonical backlog and its plan. Its source is part of M. Do not reset its provider status or old review lineage. F-X284 opening review and approved S96.1 design decisions precede implementation as sprint policy, not a newly invented formal product dependency. Resource serialization is required for comparison.rs, revision.rs, document.rs, existing Rust/Python/CLI carriers and HLD03/04/10/12 shared with other sprint work. No source claim or writer lease is granted by this draft.

## Native inputs and actual evidence identities

N denotes `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh`. `.claude/scratch/S96.1-design-inputs/notes/NATIVE_INPUT_IDENTITIES.json` verifies each retained actual file and its Word-part hashes.

| Exact Word-saved input | SHA256 | Recorded result |
|---|---|---|
| N/word-saved/native-f430-middle-pending.docx |747eb0553fdb56c5bda5d9dd4de9bd271f1e54f82a11c7a96690f516ccceebfb| Open/list/member-preserving no-op. Accept/Reject/unrelated compare refuse inside-revision B. |
| N/word-saved/native-f430-mixed-pending.docx |f5819e953c23392e1293d0a0a4706e4c27d200bc2ed3c76cd266c17cd471500d| Accept All succeeds. B reject/Reject All refuse final mark. First A success removes all markers while B stays pending. |
| N/word-saved/native-f430-mixed-AB-acceptA-acceptB-intermediate.docx |b9abda095682a28d4c1ab6a4522ca95d1334ad092c5479598e9d396a67c7f989| A completed, B pending. B accept succeeds, B reject refuses. |
| N/word-saved/native-f430-mixed-BA-acceptA-acceptB-intermediate.docx |b62433a33a7085406a981c412aabdf6ac16f4ee860d141842ed5b5fcc3f68132| B completed, A pending. Tested A destinations succeed. Not a pass for the other inputs. |

Recorded RC3 wheel SHA1489fbdc9342dde1c1126c582958d64cae116bd1393b4cdced8d2458c30af903 and Native0012cfe57ef13b760c049ea21479ffbe9bfc6cbc99deab218709680c8fd537e6 are historical failing producers, not current-source reruns. Native app/build and actions are in N/NATIVE_NOTE_FAMILY_ACTIONS_BATCH1.json and BATCH2.json. Actual product outcomes are N/native-middle-rc3-runtime-probe-1/RESULT.json and N/native-mixed-rc3-runtime-probe-1/CORRECTED_RESULT.json. Keep original RESULT/stdout, definition-inventory correction and12immediate-action atomicity failures. No SDK pass for later derived runtime outputs is inferred from the native inputs' earlier SDK results.

## Acceptance criteria

The original45A/14G contract is preserved by the attached literal crosswalk. The following rows target the carried failure families and do not replace it.

| ID | Input | Required observation/refusal | Consumers | Local proof | Final proof |
|---|---|---|---|---|---|
|A287-1| Exact old native saves plus indistinguishable-baseline witness | Retain actual failures and input identities. No new proof assigned to old orphan B. Approved narrow destructive legacy boundary preserved, safe operations proved without owner inference | Native/Python/CLI | Existing source trace and proposed near-twin regression | Approved Q-S961-02 and truthful old-input disposition |
|A287-2| New comparison definition add/remove | Explicit versioned P/D/O payload from actual original/edited owners, B/N coherence, token/id allocator collisions and raw neighbor preservation | Compare through public routes | Real old-producer RED and new-output GREEN in existing integration carrier | Actual new native Word save/reopen and exact graph/SDK |
|A287-3| New version N-loss after actual Word save | Full current reference/owner proof permits only the explicit approved topology destination. Refuse ambiguous/inconsistent near-twin | All/author/date/id resolution | Actual originally-unused retained-owner producer versus D01 topology addition, wrong/multiple/collapsed/overlapping interval and partial selection | Same actual native outputs through current installed wheel/CLI, both author orders |
|A287-4| Mixed pending A/B, A first and B first | Keep open markers while actual admitted note/reference work remains, settle once after last action, no session history | Native/Python/CLI | New lifetime-only RED/GREEN with real marker inventories after each action | Native family, both accept/reject choices, save/reopen between actions |
|A287-5| Whole-note reject vs retained-note final paragraph edit | Only positively proved absent-baseline definition removed before generic render. Ordinary final-mark guard remains | Shared resolver | Different discriminator: original unused-note twin and extra unselected payload/ref | SDK destinations and actual no-repair reopen for admitted new output |
|A287-6| Zero/one/many units, completed imported marker and unrelated body edit | No false pending, marker leak, stale part-presence vote or broad marker deletion | Shared validation/settlement/compare | Exact before/after raw marker spans, no-op, second comparison, second resolution | Existing original A/G closure at integrated source |
|A287-7| Error before/after earlier successful action | Byte/package/cache/serial/held-state atomic relative to immediate input, original successful step retained | Native/Python/CLI | Fault/refusal and bad grammar controls in current carriers | Fresh installed public consumers and output absence on refusal |
|A287-8| All unaffected original45A/14G rows | Normal/special/unused/opaque/relationship/settings/selectors and Q28 rules unchanged | All original consumers | Scoped affected cohort, existing regression controls | Final differential/risk/full/artifact union, no generic performance or native Cartesian campaign |

A287-2/3 require actual new-output proof and qualification. Q-S961-02 resolves A287-1 scope with the narrow legacy disposition, without turning old failures into passes.

## Test matrix

| Case | State | Expected distinction | Wrong implementation rejected |
|---|---|---|---|
|T1| Same legacy current bytes, two possible baseline histories | No absent-baseline proof is established by the current decoder or proposed history witness | Same author/time/adjacency/whole-insertion heuristic |
|T2| V1D01 vs legacy orphan vs contradictory V1D11/owner payload | Only exact admitted V1 with positive contained-reference binding and actual source D supplies topology proof | Upgrade old B implicitly or trust any prefix |
|T3| Current note ID renumbered, identical revision ids/token coincidence | Follow actual physical ref target, never O or token as current id | Stable-numeric-id assumption |
|T4| N survives, N lost, mismatched N, duplicate token/id, foreign path | Positive new pair agrees, qualified new loss path explicit, malformed/ambiguous refuse | Blanket missing-N acceptance |
|T5| A resolves first with unbound B pending, then B accepts/rejects/reopens | Lifetime remains source-determined until actual settlement, no broad zero-marker early retirement | Count only supplied custody units or preserve markers forever |
|T6| Completed imported marker with no note work and unrelated body revision | Existing preservation/retirement boundary, unrelated body revision does not prolong note work | Global-any-revision pending scanner |
|T7| Extra unselected note payload, live reference or existing unused definition | Retained/refused atomically, generic final-paragraph guard remains | Remove any all-inserted-looking note |
|T8| Omitted/normal at signed IDs, specials/empty/unknown/opaque/unowned companions | Original classification/part predicate and relationship closure unchanged | Positive-id-only or delete-entire-part workaround |

No binary fixtures are added to the repository. Construct local discriminators in existing carriers from raw XML with authenticated native-structure facts. Exact native documents remain outside the crate and bind final external evidence. The two temporary witness copies described by the pinned ambiguity JSON are reasoning artifacts, not two executed product histories.

## Rejected alternatives

- Remove B-inside-revision or final-paragraph guards without positive replacement proof.
- Infer a lost N owner from token/current id, author/time, adjacent reference or whole inserted paragraph.
- Restore/delete native markers to force a successful outcome, or silently narrow public comparison support.
- Treat SDK validity as successful resolver/native behavior.
- Persistent process history, whole-model/private Field equality, skipped Source reads, or new public recovery APIs.
- A generic custom metadata framework or unreviewed custom part.
- Mark the old native Reject requirement passed after qualifying only newly generated versioned outputs.

## Test plan

**Test gate**: differential, verbatim from HLD14. Default iteration is scoped `cargo check -p rdocx --all-targets`. No product test/build ran during preparation. A/B/C actual native carrier observations and SDK validation are bounded design facts, not the final differential gate.

| Timing | Carrier/command | Required proof |
|---|---|---|
| Local scoped | Existing comparison.rs/revision.rs test modules and `crates/rdocx/tests/integration_test.rs`, targeted `issue430`/new `fx287` cases | Batched actual old-source semantic RED then fixed GREEN, source/binary/log pins, setup failures separate |
| Local scoped | Existing `crates/rdocx-py/tests/test_core.py` and CLI integration carrier | Real public all/author/date/id, held/fresh, no-op and atomic output checks. Current ordinary artifact identity, not source-only AST |
| Local scoped | Affected all-target/all-feature Clippy, fmt and `/verify --scoped F-X287` | Zero warning, original first-cause/refusal/source preservation, actual applicable observations |
| Design facts already retained | A/B/C nonempty carrier inputs, actual Root Word saves, exact source/output inventories and SDK raw receipts | Pending interval/name retention and actual9to2 physical binding observed. No product producer/resolve result. |
| Local/final remaining | Mixed run isolation, add/remove/multiple references/selectors, unused-note producer, two family lifetime and maximum37character case | Actual implementation RED/GREEN and final external gate, no claim of universal native support from three inputs |
| Final integrated union | Newly produced two native families under actual pinned Word build, current public runtime and same-input CLI | Full accepted family/selectors/lifetime/destinations after real save/reopen. Preserve old failures and explicit legacy disposition |
| Final integrated union | Pinned OpenXML SDK3.0.1 Office2019/2021 as original note contract, complete MaxErrors0, expected-invalid controls declared before execution | Exact new native/library output bytes, all errors retained, no input postprocessing |
| Final integrated union | Existing45A/14G applicable union, installed Python3.9/3.12, typing/stubs, WASM, strict API, verified packages/size, hash/full/sprint review | Union once, not repeated per worker. Q28 exact unproved positive remains explicit and is not rerun as a fabricated pass |

## HLD impact

- `docs/hld/03-architecture.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/14-development-backlog.md`

Describe actual implemented source authority, two private formats, pending-lifetime semantics, unchanged ordinary API/refusal and exact legacy/native boundary before source freeze. HLD04 owns payload placement and package cleanup. HLD12 keeps old failures/Q28 honest. HLD14 must reflect any explicitly approved amended legacy requirement. No historical completed plan or native receipt is rewritten. Do not edit unlisted HLD sections silently. This revised copy proposes a concrete format for approval, not an implemented current mechanism.

## Risk routing

| Matched canonical trigger | Concern and added verification |
|---|---|
| Parser/serializer and XML relocation | HLD04/06 mandatory reading, expanded names, exact pair/child order/cardinality, namespace aliases/foreign opacity and byte-preserved neighbors |
| Published behavior/PyO3 | HLD10, unchanged callable/error signatures, intentional persisted comparison-output delta, actual public runtime/typing and strict API/package checks |
| External oracle/compatibility | Differential skill, actual Word/SDK versions/input/output custody, Word rename/renumber/preservation facts separate from current source agreement |
| Shared semantics and imported projection | Actual native/Python/CLI compare/list/resolve/reopen maps, legacy/new and zero/one/many states, actual current IDs rather than token chronology |
| Cached read facts/lifetime | No retained cache introduced. Transient before/after actual note-work observation includes real publishers, held/fresh/reopened proof and no skipped reader |
| Completion/evidence adoption | Keep original provider/caps, completed versus open boundary, issue430/legacy limitation and affected capability-owner policy truthful |

No layout/font/units/theme optimization, dependency-edge change, new source file/trait/module/crate/feature, raw-XML public API or numerical budget is proposed. Native output inspection is not a deterministic baseline recorded against system fonts. Full hash baselines remain deterministic.

## Hash harness

Expected no change to existing49sample keys, subject to actual final check. Newly versioned comparison marker bytes are an intentional behavior/output change requiring a separately labelled reviewed commit with exact delta. Do not fold it into a move or silently re-record baseline. Investigate any harness delta before adoption.

## Implementation checklist

- [ ] Confirm Root adoption of exact revised format contract and authenticated A/B/C evidence. Q-S961-02 is already answered.
- [ ] Recheck actual dependency/source/claim Base, preserve other sprint writers and original review lineage.
- [ ] Add actual unused-baseline producer, wrong/collapsed/multi-target/overlapping interval, mixed-run preservation, endpoint-only cleanup, false-pending/leak and generic final-mark controls in existing carriers. Do not claim the hypothetical dual-history witness was admitted.
- [ ] If approved, implement selected versioned producer/reader and transient lifetime fix, no public expansion or legacy inference.
- [ ] Preserve actual original45A/14G and independent Q28 boundary, raw failures and immediate-action atomicity.
- [ ] Update exactly the adopted HLD impact list before freeze.
- [ ] Record actual RED/GREEN/scoped evidence and obtain real independent microscope.
- [ ] Prepare truthful handoff with exact remaining native/SDK/runtime/final riders, no worker ledger totals.
- [ ] Only after actual approved final union, reconcile existing delivery/issue/capability records through normal completion.

## Open questions

### Material product/contract choice, for Root's consolidated round

**Q-S961-02: answered by the user on2026-11-09.** The recommended future-output durable-custody repair and operation-specific legacy handling are selected. Destructive legacy operations may refuse atomically only when necessary proof is absent. Safe legacy behavior remains required. The exact old-input destructive-success promise is amended, while its failures remain recorded. No candidate grammar or unproved ownership rule is approved.

### Factual/engineering obligations, not user preference questions

The legacy alternate unused-note history remains an unexecuted/unadmitted reasoning witness. A/B/C do not change that status. Do not claim a validated pair of identical-byte admitted histories or a universal impossibility proof. This is not an independent blocker to the already approved narrow legacy disposition or the concrete forward-format design: that contract does not infer legacy owner/baseline and does not require a theorem that no imaginable recovery exists. Before scoped implementation completion, construct a valid actual unused-baseline producer control in the existing carrier and show it cannot acquire D01 or wrongful whole-definition retirement. If implementation instead depends on admitting the exact old alternate history, that unperformed admission is a concrete blocker to that additional claim, not a PASS.

Remaining implementation/final proof is explicit: preserve all actual source/admission/namespace/resource/first-cause checks, mixed-run source isolation, complete reference selection, safe legacy wrapped-B ownerNone, endpoint-only cleanup, zero/open/completed lifetime, both author orders/reopens, add/remove and max37character family. Actual A/B/C resolve the specific pending-carrier preservation and note9to2 binding uncertainties. They do not resolve these other proof obligations or approve the feature.

## Contract closure result

Concrete proposed design is ready for Root's canonical closure review, not self-approved. Q-S961-02 is answered. The physical binding predicate is now exact and has bounded A/B/C producer support, including N loss and actual9to2 note renumbering independent of O. No additional material user choice is identified. The literal original45A/14G rows and narrow legacy disposition remain intact. Implementation, actual current producer/resolver evidence, other affected layouts/selectors/native families and final gates remain pending. If Root does not adopt the candidate, status stays draft and no worker may start it. No completed provider or review allowance changes.

## Original acceptance crosswalk

The provider rows below are literal contract inputs. Historical status annotations are not current S96.1 passes. They remain subject only to the explicit approved recognition and narrow legacy dispositions above.

# Original45A/14G preservation crosswalk

Literal source rows from the completed F-X272a contract. Historical timing/status wording remains historical. F-X287 does not reset provider status, alter Q29, or convert the independent Q28native exception into a pass. No row is removed.

## Acceptance rows

### A430-1, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:476`
| A430-1 | Two paragraphs, note 1. Edited three, middle seller note 2 | New paragraph and note tracked, note 1 and payment preserved | `issue430_comparison_inserts_a_middle_paragraph_with_a_new_footnote` |

### A430-2, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:477`
| A430-2 | Sole note, edited without note | Accept removes part, relationship and content type, reject restores | `issue430_comparison_removes_the_sole_normal_footnote` |

### A430-3, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:478`
| A430-3 | Note text changes | Two revisions, accept edited, reject original, part retained | `issue430_comparison_keeps_two_revisions_for_a_footnote_text_edit` |

### A430-4, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:479`
| A430-4 | Ignored footnote with added or removed reference | Original part retained, dangling added refuses, removed leaves unused note | `issue430_comparison_ignores_footnote_story_without_a_dangling_reference` |

### A430-5, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:480`
| A430-5 | Note insertion and no-note control | Payment paragraph zero revisions and exact bytes in both | `issue430_comparison_preserves_the_following_paragraph_with_a_no_note_control` |

### A430-6, Unchanged regression or preservation guard. Exact independentQ28native positive remains unproved, library requirements retained
Source `.claude/plans/F-X272a-design.md:481`
| A430-6 | Added note with two references, one custody unit | Listing shows every revision element separately. Id selector is partial and refuses unless it covers every element. Author, date and all resolve every element when metadata matches. Definition kept while referenced | `issue430_comparison_custody_selection_agrees_across_id_author_date_and_all` |

### A430-7, Unchanged regression or preservation guard. Exact independentQ28native positive remains unproved, library requirements retained
Source `.claude/plans/F-X272a-design.md:482`
| A430-7 | Deleted note with retained second reference | Accept removes only resolved reference, keeps definition | `issue430_comparison_cleanup_keeps_notes_with_retained_references` |

### A430-8, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:483`
| A430-8 | Imported unused note, separator, opaque child | Exact bytes through compare, accept, reject and reopen, no prune | `issue430_comparison_preserves_imported_unused_footnotes_and_separators` |

### A430-9, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:484`
| A430-9 | Colliding custody names and ids | Edited rebinds names and ids, reference owner decides | `issue430_comparison_rebinds_colliding_imported_custody_markers` |

### A430-10, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:485`
| A430-10 | Valid ambiguous custody pair | Atomic refusal with location, no package change | `issue430_comparison_refuses_ambiguous_imported_custody_markers` |

### A430-11, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:486`
| A430-11 | Endnote text edit | Two revisions, add or remove refuses | `issue430_comparison_endnote_text_edit_nonregression` |

### A430-12, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:487`
| A430-12 | Late failure after part creation | Document, package, relationships, overrides, handles and output unchanged | `issue430_comparison_note_part_failure_is_atomic` |

### A430-13, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:488`
| A430-13 | Explicit normal at 0 and positive, text change | Normal at every id, no refusal | `issue430_comparison_treats_explicit_normal_at_any_id_as_normal` |

### A430-14, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:489`
| A430-14 | Omitted-type nonpositive, untouched and changed | Normal at every id, untouched bytes preserved, change tracked as normal | `issue430_comparison_treats_untyped_nonpositive_owner_as_normal` |

### A430-15, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:490`
| A430-15 | Edited equals original plus one unreferenced note | Bounded refusal, Q-A430-04 closed, original unused note preserved | `issue430_comparison_new_unused_note_pending_decision` |

### A430-16, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:491`
| A430-16 | Empty and unknown at 0 and positive, untouched and changed | Parser read preserved: empty and unknown at 0 read `Separator`, at positive id `Normal`. Untouched bytes preserved, no revisions. Changed owner bytes or reference refuses. Q-A430-11 | `issue430_comparison_preserves_untouched_and_refuses_changed_invalid_note_type` |

### A430-17, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:492`
| A430-17 | Created part, added note, reopen, reject | open `0/1`. Reject removes the normal definition and reference. `N = 0`, `R = 0`, `base = 0`, so the part, relationship, content type, own `.rels`, unshared targets, synthesized specials and both markers are removed | `issue430_comparison_created_note_part_reject_survives_reopen` |

### A430-18, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:493`
| A430-18 | Special-only part plus added normal note, reopen, reject | open `1/1`. Reject removes the added normal definition and reference. The original had no normal definition, so `N = 0`, `R = 0`, `E = false` and `base = 1`, and the predicate preserves the original specials and part while retiring both markers at settlement. Accept retains the added definition, reference and part | `issue430_comparison_special_only_part_reject_survives_reopen` |

### A430-19, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:494`
| A430-19 | Deleted sole note toward edited-absent, reopen, accept | open `1/0`. Accept removes the normal definition and reference. `N = 0`, `R = 0`, `E = true`, so the part, relationship, content type, own `.rels`, unshared targets and both markers are removed. Reject keeps the definition and part | `issue430_comparison_edited_absent_part_accept_survives_reopen` |

### A430-20, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:495`
| A430-20 | Deleted sole note toward special-only, reopen, accept | open `1/1`. Accept removes the normal definition and reference. `N = 0`, `R = 0`, `E = false`, `base = 1`, so imported specials and part are retained and both markers are retired at settlement | `issue430_comparison_edited_special_only_part_accept_survives_reopen` |

### A430-21, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:496`
| A430-21 | Part-root alias and type, local shadow, self-contained owner | Bound namespace decides, foreign local `type` reads Omitted | `issue430_comparison_resolves_note_type_in_effective_namespace_scope` |

### A430-22, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:497`
| A430-22 | Multiple open units in a created part, reject one, reopen, reject rest | First reject keeps the part because another open unit remains. Final reject has `N = 0`, `R = 0`, `base = 0`, so the part, synthesized specials and markers are removed | `issue430_comparison_part_presence_survives_partial_resolution` |

### A430-23, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:498`
| A430-23 | Open `0/1`, save, reopen, unrelated paragraph edit | Unit preserved as open, bits vote, token persistent, part retained. A later resolution applies the same predicate to the same persisted bytes. Markers preserved while open and retired at settlement | `issue430_comparison_preserves_prior_custody_against_unrelated_edit` |

### A430-24, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:499`
| A430-24 | Open `0/1` addition A and later `1/1` addition B, both orders, reopen between | Both rejected: `N = 0`, `R = 0`, `base = 0`, part and synthesized specials removed. Both accepted: present. Mixed: present. Bits vote only while their transaction is open | `issue430_comparison_folds_mixed_prior_and_new_custody` |

### A430-25, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:500`
| A430-25 | Open token 20 `0/1` addition A and later token 0 `1/1` addition B, both orders | Tokens not chronology. Both rejected: absent. Both accepted and mixed: present. The predicate reads bits, not token magnitude | `issue430_comparison_ignores_token_numeric_order_for_part_presence` |

### A430-26, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:501`
| A430-26 | Save and reopen between selective operations on a multi-unit part | The resolver reads the same open units from persisted markers and wrappers with no in-memory record. Rejecting one keeps the part and a retained tombstone. Rejecting the last applies the predicate | `issue430_comparison_part_presence_survives_reopen_between_selective_resolutions` |

### A430-27, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:502`
| A430-27 | Last revision and last note owner removed | Both library markers retired at settlement, removed owner bytes absent. Imported specials retained only when the predicate says present, otherwise the part is removed | `issue430_comparison_last_revision_and_note_owner_cleanup` |

### A430-28, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:503`
| A430-28 | Specials-only baseline, no normal note | No unit, `U` empty, `N = 0`, `R = 0`, `base = 1`, part present and special bytes unchanged | `issue430_comparison_specials_only_baseline_is_untouched` |

### A430-29, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:504`
| A430-29 | Untouched prior revision bytes beside a resolved unit | Prior revision-bearing owner and custody bytes preserved | `issue430_comparison_preserves_untouched_prior_revision_bytes` |

### A430-30, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:505`
| A430-30 | Open `1/0` deletion plus untouched `Empty` definition in both inputs, later unrelated edit, accept old deletion | Accept removes the normal definition. `N = 0`, `R > 0`, so the part is present and invalid bytes are retained regardless of `E`. Markers retired at settlement | `issue430_comparison_preserves_unowned_invalid_definition_when_created_addition_is_rejected` |

### A430-31, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:506`
| A430-31 | Open `1/0` deletion plus untouched opaque root content in both inputs, later unrelated edit, accept old deletion | `N = 0`, `R > 0`, part present, opaque bytes and imported specials retained, markers retired at settlement | `issue430_comparison_preserves_unowned_opaque_content_when_created_addition_is_rejected` |

### A430-32, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:507`
| A430-32 | Open multiple units plus untouched invalid definition, reject one, reopen, reject rest | First reject leaves other open units, part and invalid retained. Final reject `N = 0`, `R > 0`, part present, invalid retained, markers retired at settlement | `issue430_comparison_part_presence_survives_partial_resolution_with_unowned_content` |

### A430-33, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:508`
| A430-33 | Native normalized pending fixture: token 7 names, body insertion id 1, note insertions ids 2 and 3, note marker parent `ins` | Recognized as pending, not ordinary bookmark or tombstone. Listing shows three revision elements. Id selectors 1, 2 and 3 are partial and refuse. Token 7 selects nothing in this fixture and leaves the unit pending. Author, date and all resolve every element when metadata matches | `issue430_comparison_recognizes_word_normalized_custody_without_id_equality` |

### A430-34, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:509`
| A430-34 | Partial numeric, author and date selectors on a normalized unit | A selector covering some but not all unit elements refuses atomically with no output change. A selector covering none leaves the unit pending. A selector covering all resolves the unit. Token coincidence follows the same actual-id rule | `issue430_comparison_refuses_partial_custody_unit_selection` |

### A430-35, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:510`
| A430-35 | Library Accept All and Reject All destinations | Accept keeps the normal definition, imported specials and part and retires both markers at settlement. Reject removes the part, relationship, content type, specials and both markers. Word's retained separator-only bytes are observed separately and are not the library postcondition | `issue430_comparison_all_resolution_restores_destination_states` |

### A430-36, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:511`
| A430-36 | Library resolution then reopen, and imported Word-resolved markers | After a library resolution, no library markers remain in the settled part and the destination state reopens. An imported Word-resolved marker is read as completed ownership, preserved byte-for-byte when untouched, excluded from `U`, and retired when the owner or part is edited | `issue430_comparison_reopen_distinguishes_library_and_imported_markers` |

### A430-37, Unchanged regression or preservation guard. Exact independentQ28native positive remains unproved, library requirements retained
Source `.claude/plans/F-X272a-design.md:512`
| A430-37 | Multi-reference owner, one custody unit | All references belong to one unit. A selector covering one reference element only is partial and refuses. Author, date and all covering every element resolve the unit | `issue430_comparison_multi_reference_custody_unit_selection` |

### A430-38, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:513`
| A430-38 | Unrelated prior revision ids beside token identity | Prior normalized unit ids 1, 2 and 3 are not compared to token 7. The unit is recognized by owner and token, preserved through an unrelated edit, and not reclassified as an ordinary bookmark or a completed imported marker | `issue430_comparison_preserves_prior_custody_with_unrelated_revision_ids` |

### A430-39, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:514`
| A430-39 | Completed cycle with reopen: accept `1/0` deletion to absent, reopen, accept `0/1` addition, reopen, accept `1/1` removal toward separator-only | Each transaction settles on its own, so no prior live revision and no stale bit remains. The final `1/1` unit has `base = 1`, so the part remains separator-only. Completed provenance does not force the last part absent | `issue430_comparison_completed_cycle_reopen_does_not_force_absent` |

### A430-40, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:515`
| A430-40 | Accept a `0/1` addition, then reopen and edit the same retained normal note | The normal note remains and both markers were retired at settlement. The later edit is an ordinary text edit with no custody and no stale revision | `issue430_comparison_accept_then_edit_retained_note_is_ordinary` |

### A430-41, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:516`
| A430-41 | Imported Word-resolved marker untouched, then owner edited | Untouched marker preserved byte-for-byte and excluded from `U`. When the owner or part is edited, the completed marker is retired before new custody. No user content is rewritten | `issue430_comparison_preserves_and_retires_imported_word_resolved_markers` |

### A430-42, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:517`
| A430-42 | Token coincidence with a unit id: token 7, current ids 7, 8 and 9 | `accept_revision_id(7)` selects one unit element, partial, refuse. It is not a no-op. Recognition does not assume token inequality | `issue430_comparison_token_coincidence_with_unit_id_is_partial` |

### A430-43, Unchanged regression or preservation guard
Source `.claude/plans/F-X272a-design.md:518`
| A430-43 | Token coincidence with an unrelated revision: token 7, unit ids 1, 2 and 3, unrelated id 7 | `accept_revision_id(7)` selects the unrelated revision, not the unit. The unit remains pending and the unrelated revision resolves normally | `issue430_comparison_token_coincidence_with_unrelated_revision_is_not_unit` |

### A430-44, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:519`
| A430-44 | Open `0/1` addition A, save and reopen, later `1/1` addition B, reject both in either order with reopen between | After both, `N = 0`, `R = 0`, `base = 0`, so the part, synthesized specials and every marker are removed. The still-open creation lifetime is unwound, not left as a separator-only part | `issue430_comparison_rejects_mixed_creation_lifetime_to_absent` |

### A430-45, Direct affected native/selector/lifetime/destination repair coverage
Source `.claude/plans/F-X272a-design.md:520`
| A430-45 | Same persisted bytes from a current comparison and from reopen | Both resolve identically. No current-versus-prior class, no in-memory history, no token chronology. A unit emitted now and the identical reopened unit have the same outcome | `issue430_comparison_open_lifetime_is_byte_determined` |

## Gate rows

Source `.claude/plans/F-X272a-design.md:623`
| G430-01 | A430-1 to A430-4, A430-13, A430-17 to A430-45 | Native note records, hidden bookmark retention, wrappers, paragraph marks, persistent tokens, normalized revision ids, pending, retained and completed markers, save and reopen | Pre-approval for note-body records. Full retention and algorithm behavior are final riders | Synthetic insertion and deletion fixtures partly observed, full behavior unproved |

Source `.claude/plans/F-X272a-design.md:624`
| G430-02 | A430-2, A430-7 | Selected-reference cleanup and preserve on retained reference. Selected-reference cleanup is observed on the sole-reference control. Retained-reference preservation is a library invariant for imported shared-reference XML. The tested two-direct-reference representation was refused by Word 16.114.1, so no positive native retained-reference observation exists for it | Pre-approval for selected-reference cleanup. Retained-reference native positive deferred to a final rider pending a Word-admitted representation | Sole-reference cleanup observed. Controlled shared-reference negative recorded. Retained-reference positive not claimed. Library preservation not waived |

Source `.claude/plans/F-X272a-design.md:625`
| G430-03 | A430-2, A430-8, A430-17 to A430-20, A430-24, A430-25, A430-28, A430-44 | Absent versus special-only behavior after reopen, including unwinding a still-open creation | Pre-approval | Separator-only reject observed on the synthetic insertion and deletion fixtures, library predicate separate |

Source `.claude/plans/F-X272a-design.md:626`
| G430-04 | A430-5 | Following-payment rewrite, no-note control | Qualification debt, not a design gate | Unreduced |

Source `.claude/plans/F-X272a-design.md:627`
| G430-05 | A430-1 to A430-4, A430-13, A430-14, A430-21 | Pinned SDK validation, explicit normal and omitted type at id 0 | Final integrated union rider | Not executed |

Source `.claude/plans/F-X272a-design.md:628`
| G430-06 | A430-16, A430-30, A430-31 | Native and SDK behavior for untouched and changed empty and unknown, and unowned invalid content across save | Final integrated union rider | Not executed |

Source `.claude/plans/F-X272a-design.md:629`
| G430-07 | A430-23 to A430-32, A430-39, A430-40, A430-44, A430-45 | Open custody, mixed transactions, completed cycle, accept-then-edit, the predicate and settlement cleanup after reopen, byte-determined outcomes | Design self-review. Native observation is a final rider | Not executed |

Source `.claude/plans/F-X272a-design.md:630`
| G430-08 | A430-30 to A430-32 | Unowned invalid, opaque and partial-resolution preservation, including `N = 0`, `E = true`, `R > 0` | Design self-review. No native gate | Not executed |

Source `.claude/plans/F-X272a-design.md:631`
| G430-09 | A430-33 to A430-38 | Word-normalized token persistence, note marker placement, per-element listing, partial-unit selection, both library destination outputs, multi-reference units | Design probe observed on one synthetic fixture. Multi-reference generation is not natively admitted. The controlled shared-reference negative is recorded. Selective resolution and multi-reference behavior remain not natively observed | Partly observed |

Source `.claude/plans/F-X272a-design.md:632`
| G430-10 | A430-34, A430-37 | Partial numeric, author and date selection refusal | Design self-review over existing scopes. No native gate | Not executed |

Source `.claude/plans/F-X272a-design.md:633`
| G430-11 | A430-17, A430-19, A430-22, A430-39, A430-40, A430-44 | Library destination states, originally absent part removal, still-open creation unwinding, library-emitted marker retirement at settlement and reopen | Design self-review. Native observation is a final rider | Not executed |

Source `.claude/plans/F-X272a-design.md:634`
| G430-12 | A430-41 | Imported Word-resolved marker preservation when untouched and retirement when the owner or part is edited or custody is added to that part, including the producer invariant that a library-produced open part never contains an imported marker | Design self-review. Native observation is a final rider | Not executed |

Source `.claude/plans/F-X272a-design.md:635`
| G430-13 | A430-42, A430-43 | Token coincidence with a unit id and with an unrelated revision, actual-current-id scope selection | Design self-review over existing scopes. No native gate | Not executed |

Source `.claude/plans/F-X272a-design.md:636`
| G430-14 | A430-44, A430-45 | Still-open creation lifetime, order-independent mixed-history rejection and byte-determined resolution | Design self-review. Native observation is a final rider | Not executed |



## Operative user answer and legacy boundary

On2026-11-09 the user explicitly selected the recommended approach for both Q-S961-01/Q-S961-02: "go ahead with receommended approach for both". Q-S961-02 authorizes versioned durable custody on newly produced comparisons and operation-specific legacy handling. It does not approve a candidate grammar or implementation. This concrete revised format is proposed separately for Root's normal technical design approval.

Legacy naming or file age alone is never a refusal condition. Safe legacy read/list/no-op, accepting existing revisions without retiring an unproved definition, and unrelated comparison preserving custody/revision bytes remain required when existing structural, namespace and admission checks succeed. Extend the read-role admission for the observed B nested directly in a modeled body revision without assigning it owner. Preserve ownerNone when N is lost. No following reference, author/time, token/current ID or wholly inserted paragraph becomes legacy ownership. Destructive legacy operations may refuse atomically only when necessary owner or definition-baseline proof is absent. This explicitly amends the old demand that every exact already-saved legacy failure resolve successfully, while preserving all failed receipts and immediate-input atomicity. Q28 remains independent. A legacy N-present unit still receives every existing positive coherence check. Unknown/opaque source is preserved rather than silently reclassified.

## New-issue coordination

F-X291 owns Issue446 word-output coalescing, F-X292 complete comment-thread movement, F-X293 properties-only grid-span emptiness and F-X294 separate default/sparse comparison slowdown. None replaces this story's acceptance. Coordinate actual shared comparison/revision/document sources, existing integration carriers and HLD files exclusively. Providers F-X272a and other completed S96 stories remain done with historical review lineage/caps unchanged.

## Preparation status

Root adopted this revised draft after inspecting the source predicate, A/B/C observations and exact output/SDK evidence. The original45A/14G crosswalk rows were compared verbatim with the earlier canonical draft and remain unchanged. The earlier draft remains in the read-only preparation patch. No product patch, claim or completion occurred. All failed preparation and historical product receipts remain retained.


## Initial contract approval, 2026-11-09

Codex completed the canonical semantic contract closure and approved the concrete source repair and its exact local/final obligations. Both user scope decisions are preserved. Existing callable consumers, imported states, payload/owner/lifetime boundaries, acceptance criteria, local/final evidence, actual dependency status, risk routing and definitive initial HLD impact were reconciled against released M. Historical preparation wording describes its earlier stage and does not override this approval. Approval supplies no execution, actual provider completion or final acceptance. Any production repair outside the precise approved scope requires a revised closed and reviewed contract before product edits. The actual opening F-X284 checkpoint still precedes product implementation.
