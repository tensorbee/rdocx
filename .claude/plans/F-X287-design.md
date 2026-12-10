# F-X287, Repair note comparison after Word-save normalization

**Status**: completed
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

Positive live current-owner predicate. Actual completed paragraph intervals and explicit owner-unbound tombstones use section C1 below:

1. For live pending custody, decode exact V1 and qualify one matching start/end pair, unique name/part-local pair ID, ordered admitted same-parent reference-wrapper interval. Validate names/namespaces/attributes and actual relationship owner. Refuse duplicate/missing/reversed endpoints, overlapping V1 live payload intervals, multiple current targets, another custody endpoint in payload, or any unsupported path. Preserve unrelated ordinary bookmarks and opaque neighbors under existing policy.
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

### C1. Proposed completed and disappearing-owner tombstone closure, revision2

This technical revision requires independent affected review and Root adoption. It preserves N, the actual successful legacy operation and full unselected live binding. New completed/root roles are not yet implemented or qualified.

#### Exact replacement for the B reader/transition contract

A newly emitted live V1 B remains exactly as approved: one qualified reference-only run, bracketed by its matching endpoints inside the actual admitted insertion/deletion wrapper. D is actual prepared definition membership and O remains immutable provenance. New production never emits D00 or D11. Pending reference and note revisions keep their actual ordinary selectors and complete current-reference closure.

A completed V1 B is distinguished from live pending custody by the entire actual current owner graph, never by file age, token, author, O or an assumed adjacent run. Admit the following finite roles after the same qualified name/pair/cardinality checks:

| Role | Exact physical shape | Owner and work rule |
|---|---|---|
| Live V1 | Nonempty interval containing one actual reference-only run, both endpoints in its admitted ins/del parent | Positive owner comes only from the enclosed current reference through actual normal-definition discovery. Every actual note/reference revision is in the complete unit. |
| Completed interval | Same one-run interval directly under an admitted non-note paragraph after its wrapper was unwrapped | Same positive physical binding, but the actual normal-owner and every actual reference to it have no remaining admitted revisions. Any pending owner/ref work in this role refuses. A surviving N still agrees token/P/D/O and current normal owner. |
| Paragraph tombstone | Matching EMPTY V1 pair at an actual admitted non-note paragraph boundary | With no N, ownerNone. If N remains because the definition was retained, it must be its qualified first-paragraph pair with matching token/P/D/O, actual unique normal owner, and no remaining actual note/reference work for that owner. This completed N association supplies no missing historical baseline or current reference by adjacency or O. A pending N with collapsed B refuses. |
| Main-body tombstone | Matching EMPTY B pair of either strictly decoded existing format, at an actual direct-child boundary of the main part's qualified w:body before final sectPr, or any such boundary before body close if sectPr is absent | Always ownerNone, including if matching N survives. It supplies only its validated P vote and the exact fields of its persisted format, with D/O present only for V1. It cannot select/group or delete a definition. Any N counterpart must be actual matching completed metadata with no note/reference work for its own physical normal owner. Known custody with live/nonempty root payload, N at root, wrong root or another story root refuses. |

The main-body role is a narrowly explicit new EMPTY tombstone role for both strictly decoded persisted formats, not promotion of arbitrary body raw XML into typed story content. A captured legacy pair retains only its existing token/P/family/pair metadata. It receives no D/O, V1 upgrade, inferred owner or new historical assertion. The fresh live producer remains V1 only. Root pairs never supply owner through N, O, adjacency, author or token. This role is not valid for a fresh live producer, reference-bearing root interval, opaque/foreign body lookalike or unrelated root. Normal generic XML preservation remains unchanged. Root has verified the pinned Microsoft OpenXML3.0.1 primary Body child list and endpoint-parent lists include bookmarkStart and bookmarkEnd. This source fact is not actual SDK validation of a derived output.

#### Exact transition and destination rule

Retain N while its actual definition is retained, as required by preserved F272a3.7. Retire N only with its definition or at actual part settlement/established completed-input retirement. Do not delete N to avoid completed-owner proof.

Capture the actual prepared before-state: every positively bound live unit, its exact current owner and complete actual reference/note revision closure, selection result and validated owned endpoints. Classify complete selection, partial selection, zero selection, already completed metadata and already owner-unbound metadata separately. A partial live selection keeps the existing immediate refusal. Only a FULLY SELECTED, positively validated live unit may transition to completed/tombstone status after its actual work is resolved. A selected containing row/paragraph/table is not complete selection of a distinct inner unit.

An UNSELECTED live unit, including a live V1 unit with N lost, must retain its actual live interval, current physical owner and complete reference/note binding through the actual renderer. Its identity and raw protected content may rebase through supported unchanged source passage, but cannot be replaced by ownerNone, collapsed/root metadata or another adjacent reference. Match its complete before/after positively bound actual unit and revision metadata through the same reader. If a selected outer container would erase or alter that unselected live unit, stage atomic refusal before publication. An ownerNone after-state cannot establish preservation. Fully selected units may normalize only after proving their own selected work completed, while already completed/unbound metadata may be retained or relocated as metadata without acquiring ownership.

After the real selected generic render, retain a fully resolved unit's completed interval at its surviving actual paragraph boundary when that interval survives and satisfies the completed role. If the reference was removed but its endpoint pair survives, it is an empty paragraph tombstone. If a selected paragraph/table/container removes a fully resolved unit's pair, or removes already completed/unbound metadata, while other actual normal-note/reference work remains, relocate only that validated empty B pair to a surviving admitted non-note paragraph in its same story part. Keep the original surviving paragraph site when available. Otherwise choose the first actual admitted paragraph in source order, immediately after its existing pPr if present. An existing empty paragraph may be expanded only by the necessary empty-element delimiter change, preserving its exact name/attributes/namespace and adding no text or new paragraph owner. All payload, foreign/user bookmarks, neighbors and their order remain unchanged.

If no eligible paragraph remains in the original story part, use the explicit EMPTY main-body tombstone in the actual main document part immediately before its final sectPr, otherwise body close. This one fallback also covers a removed eligible paragraph/container in a related body-reference story. It never applies to an unselected live unit, whose actual binding must survive or whose containing operation refuses atomically. Close the original endpoint namespace scope before relocation. Preserve its actual pair id and full persisted name when unused at the main destination. On an actual part-local pair-id or full-name/token collision, use the existing reserved allocator and collision-reconciliation rules, updating only that positively captured unit's own paired ids and, if necessary, token/name and matching retained N consistently. Preserve its actual P and, for V1, D/O, format and all unrelated attributes. A legacy orphan with no N is never given one. Include all actually qualified bookmark ids/names in the target collision census, including ordinary direct-body bookmarks. Pair ids and tokens remain unrelated to current revision selectors or chronology. Do not fabricate a paragraph, keep a removed table, move normal content, resurrect an owner/definition, or transfer/rewrite another unit's P bits. There is no other root-role expansion.

Reader eligibility is independent of this writer insertion point. Zero, one or many root pairs are valid. Each pair has adjacent empty endpoints in the same actual main-body parent, with no intervening payload, exactly its two qualified id occurrences and one owned name per relevant part. Inter-pair whitespace or ordinary body children do not join separate pairs into one interval. No pair can cross, overlap or enclose another pair. Existing root pairs keep their exact relative order and position. Newly relocated pairs are inserted at the writer boundary in their captured source-discovery order (actual part inventory/source order), never token or author chronology. Several new pairs form consecutive independent empty pairs, not a shared group with a special last member. Later ordinary paragraph/table append may legally follow an older pair before sectPr. Reader/identity checks do not require terminal proximity, a terminal-only group or whole-body byte equality. A root pair after final sectPr, under another root, with live/nonempty payload or invalid pairing refuses.

If no actual note/reference work remains, retire existing recognized endpoints directly. There is no need to emit a new root tombstone at final settlement. If the operation began with no actual note work, preserve untouched completed imported markers under the existing completed-input policy. An unrelated body revision never reopens them. Immediate-input atomicity and exact selected/unselected revision counts remain unchanged. There is no session history.

#### Readers, normalization, collision and cleanup closure

- `note_markers` keeps qualified XmlTree attributes, actual admitted paragraph ownership, exact global pair cardinality and all opaque exclusions. Only the explicit qualified main-body empty-tombstone role bypasses the paragraph requirement for either strictly decoded format. Pair-id occurrence counting includes actual qualified body-root endpoints alongside actual paragraph endpoints, so ordinary root bookmarks cannot alias a custody pair. Preserve the existing unknown/prefix-only/foreign/opaque lookalike policy. A name that is not a complete recognized format remains ordinary preserved XML under its existing parser rules. A fully decoded known convention in this admitted role with invalid pairing, contradictory P/D semantics, unsupported N/root role or live/nonempty root payload refuses as a custody inconsistency, not a new generic XML error. V1 D00/D11 and impossible D/P combinations are known semantic contradictions, not fresh topology proof. No raw XML declaration/entity/namespace/resource policy is broadened or tightened by recognizing this role.
- `validate_footnote_custody` continues actual internal relationship/normal owner discovery and all-reference-site closure. Direct-paragraph completed intervals must have zero actual owner/reference revision work. Main-body tombstones never get a positive unit owner from N, O, following references or token. A physical current reference in a root pair is invalid, not permission to recover ownership. N cardinality/provenance and physical normal-owner rules remain checked even for completed metadata.
- `footnote_work_pending` remains a transient full actual-source observation of admitted normal-note revisions and actual reference-wrapper work. It never binds a tombstone and excludes unrelated body revisions, special/opaque lookalikes and global-any-revision shortcuts. A positive note observation never skips required reference discovery/validation.
- Staged resolution retains the complete actual before-unit/selection facts and exact owned endpoint metadata only for the duration of that call. Before metadata normalization, prove all unselected live bindings survived and all selected-to-completed units actually completed. A final reread alone cannot recover a lost unselected binding. Include N-lost live inner-unit versus independently selected outer row as the distinct atomic-refusal discriminator. The real renderer preserves ordinary first-error/count/namespace behavior. Tombstone normalization changes only qualified owned endpoints and required delimiter expansion of an existing empty paragraph. Every after-state is re-read through the same completed/live/root rules before publication.
- Endpoint retirement and collision rewriting act on the exact paired endpoints, never the enclosed span or unrelated bookmarks. V1 rewriting preserves D/O/version, and token remains unrelated to revision ids/chronology. Root tombstone identity matching across unrelated comparison uses its exact part, qualified direct-main-body-before-sectPr role, full persisted name/pair metadata and exact endpoint bytes. It must not compare the whole body as if it were an unchanged paragraph, infer an owner, or remap solely because unrelated paragraph text changed. Different token/pair/name collisions still use the current allocator.
- Completed-input retirement must run before an affected owner/part comparison emits or changes custody. An unchanged footnotes XML early return cannot suppress retirement when that bound owner's actual reference inventory changes. Unrelated body changes retain the exact completed marker. Actual reference multiplicity and source owner matching remain the discriminators.
- The main-body marker stays ordinary preserved BodyContent::RawXml in the generic model. `CT_Body` parses unknown start/empty children as raw at document.rs13540/13570, writes them exactly through write_body_content at13688, and writes sectPr after content at13631. `CT_Body::new` allows an empty content vector. No typed bookmark/public body API or general parser grammar is added. Source/writer admission and physical offsets retain their current constructors, allowances and F309 behavior. Reopen must prove actual root bytes and model/source joins, not assume raw retention from this trace.

#### Required finite proofs, not new external campaign

1. Genuine completed versus pending discriminator: accept the first V1 addition while another unit stays pending. Its direct-paragraph completed interval and retained N reopen correctly. The same plain-paragraph interval with actual pending owner/reference revisions refuses atomically. Keep N and its current normal identity.
2. Both author orders and both reject orderings, with save/reopen between actions. Actual A=P01 creation vote must survive A's removal while B=P11 work remains, and the final normal/unowned/part/settings/relationship predicate must be order independent. Exact counts remain revision-element counts.
3. Whole paragraph merge/deletion, whole sole-row/table removal and inherited namespace scope. Preserve original content/foreign bookmarks, actual Source budgets and immediate-input atomicity. The sole-container/unused-normal6 candidate has now actually opened/listed/resolved/reopened once on the authenticated old ordinary F309 DEV artifact. Its exact old before/after state is bound below. This proves supported old-source reachability, not any new root/V1/schema behavior.
4. Zero-body no-paragraph after-state: root endpoints persist exactly before sectPr through no-op, save/reopen, unrelated body edit where available and later actual settlement. No synthetic paragraph/table/owner appears. Zero/one/many independently paired tombstones survive later ordinary paragraph and table appends, and actual part-local pair/name collisions use the reserved allocator without rewriting another unit. Genuine before/after actual Native/Python/CLI inventories remain separate from schema evidence.
5. A live N-lost V1 inner unit beneath an independently selected outer row/container must preserve its current positive binding or refuse atomically. Selecting that row alone must not authorize collapsing the unselected unit or declaring its ownerNone. Pair this with a fully selected unit and an already-completed metadata control. Preserve exact selected/unselected counts, payload and immediate input.
6. Root malformed/duplicate/reversed/overlapping/multi-target/nonempty/N-at-root/foreign-root and unknown/opaque-name controls, plus valid legacy empty-root preservation without D/O or ownership upgrade. Repeated actual references still participate in full current selection closure. A root pair with a nearby current reference remains ownerNone and cannot turn a partial/destructive legacy action into success.
7. Completed imported markers remain exact when untouched, retire on the established affected owner/part/reference change, and do not become newly open votes on unrelated body resolution. Retire only owned endpoints and preserve all other members and payload bytes.

All existing Native/Python/CLI source/held/first-error/atomicity regressions and original45A/14G remain. Actual final new-output Word families, max37, SDK3.0.1 Office2019/2021 MaxErrors0, full installed/typing/packages/WASM/hash/sprint union remain pending. Root's source-schema citation does not replace those executions.

#### Actual admitted disappearing-container input

Root adopted the one actual old-artifact proof after independent source/controller preflight. Exact input SHA c940cd5e6e43fa5c9cccea6947411ce45871a7879d5ff884371fac16abbe8ee6,2734bytes/5members, contains sole body table A row20 and A reference1, normal5 A note revisions2/3, and originally unused normal6 with actual B10 work. Opening and listing succeeded with exactly those actual ids/authors. `reject_revisions_by_author("A")` actually returned4. Output and actual reopen have no body paragraph/table/reference, normal6 and B10 only. Output/reopened ZIPs are identical SHA4266366dc8a34986c43bc7100ec4f720840da0ced21e0bde53c70fdeedde2bf2. Before-serialization package/style normalization remains separately recorded.

Actual child0/outer0 and all8 guards before/after are in `tombstone-admission-probe-1/EXECUTION.json` SHAdef6a24077b46990e2391af2f02e0672cc32e80617cb76e803fbe6260b79f295 and `child/OBSERVATION.json` SHA3a3377a61b13d1276890609e3d22cd5a01484e0a537249c71c4603cab587e321 under `/private/tmp/rdocx-s961-f287-implementation-1`. The sealed report SHAae8c00a563691a48b0f4ff827ad40044e4f047e48a5564c3fbf1487ddb88d6d1 and seal13ba73a11b942b5af95cc8d9e8f29415d018d550d1575b644cbe1e1a805532cc preserve raw input/before/output/reopen and all source/artifact identities. Root must retain these at its canonical evidence location before adoption. This actual legacy operation motivates preserving the original format fields in the empty root fallback. It supplies no D/O or positive root owner, no new V1 runtime and no schema/native proof.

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

|T9| Fully selected versus unselected N-lost inner unit under selected outer row, completed paragraph interval, zero/one/many empty root tombstones of either exact format | Exact C1 roles, selected-unit proof, closed graph, retained N, root ownerNone, before-sectPr reader and append/collision closure | Erase an unselected binding, lose P votes, fabricate D/O, use terminal-only eligibility or infer root ownership |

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

- [x] Confirm Root adoption of exact revised format contract and authenticated A/B/C evidence. Q-S961-02 is already answered.
- [x] Recheck actual dependency/source/claim Base, preserve other sprint writers and original review lineage.
- [x] Add actual unused-baseline producer, wrong/collapsed/multi-target/overlapping interval, mixed-run preservation, endpoint-only cleanup, false-pending/leak and generic final-mark controls in existing carriers. Do not claim the hypothetical dual-history witness was admitted.
- [x] Prove C1 selected-unit normalization and preserved/refused unselected live binding, completed versus pending interval/N roles, selected paragraph/container loss, namespace-safe endpoint-only relocation, zero/one/many empty main-body tombstones of either exact format before sectPr, append/collision/source/count/atomicity and both reject orders.
- [x] If approved, implement selected versioned producer/reader and transient lifetime fix, no public expansion or legacy inference.
- [x] Preserve actual original45A/14G and independent Q28 boundary, raw failures and immediate-action atomicity.
- [x] Update exactly the adopted HLD impact list before freeze.
- [x] Record actual RED/GREEN/scoped evidence and obtain real independent microscope.
- [x] Prepare truthful handoff with exact remaining native/SDK/runtime/final riders, no worker ledger totals.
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

## Completed and root tombstone contract adoption, 2026-11-10

Root read the complete v2 amendment and actual independent pass2 `.claude/reviews/F-X287-tombstone-contract-pass-2.md`, SHA256ff2590a07b24c57f3e176ae50c01b61b17ac2fe7219a21b9c310a674bdd2b6e8. The two pass1 findings and original frozen proposal/placement erratum remain preserved. Root technically adopts the precise completed interval and empty root roles, retained N rule, selected-unit transition proof and unselected live binding preservation or atomic refusal, plural reader/writer placement, namespace/collision/append/zero-body rules and finite proof obligations in C1. Empty root metadata retains exactly its original legacy or V1 format and remains ownerNone. No fabricated D/O, owner, paragraph, custom part, session history, generic XML policy or API is authorized.

Root independently consumed the actual old-artifact admission observation and all eight guards, exact A4 rejection, remaining B10, zero-body topology and byte-identical reopen. Its full raw and both proposed contracts are retained under `.claude/scratch/S96.1-design-inputs/f-x287/tombstone-contract-1`. The executed initial approved contractc6d2c465 is preserved byte-exact there. This admission supplies no new-role or schema/native proof. Every literal59 crosswalk row was independently compared byte-for-byte and is unchanged. Original failed receipts, Q28, Q-S961-02 and five-file HLD impact remain.

This explicit technical amendment permits implementing these closed roles under the existing F287 worktree claim and approved feature scope. It grants no runtime result, completed feature or delivery credit. Scoped implementation checks, actual independent microscope and every final native/schema/installed/typing/package/WASM/hash and sprint obligation remain due. Worker acknowledgement of this current contract precedes new-role source changes.

## D5 opaque-expression scope closure, 2026-11-10

Root adopts the precise paired namespace-identity proof in source-only proposal98d2261937bedfa219240a5cd6d96fefdde487db0269d2db687d03468e0c7100 together with the separate two-case erratum003b6a26625b4ff12490253b279a4d3a4cecf7aaa415f439cff99a3b4c570892. Actual independent contract review539e801fd7586015507fe1ba983c6fc48ee35b3459c3034b1c7f4596bd64d5b2 reports zero defects/smells after the repeated-repair escalation. The original source pass3, later targeted pass4 D5 finding, v6/v7 passing and failing receipts and earlier failed scopes remain unchanged. This is technical implementation scope within C1, not new acceptance, an executed counterexample or feature completion.

Keep exact own endpoints, complete persisted identity, actual part and qualified MainBody role first. Replace only the root namespace-dependency collector and its sole identity consumer. Compare actual expanded element/attribute names and effective bindings under endpoint-local shadowing. Known qualified Word id/name remain exact scalar fields. Unknown attributes, including MC values, remain opaque XML. Decode values with the existing method and preserve decoding/span/source errors. No opaque expression grammar or owner inference is authorized.

Compare the union of effective scope prefixes. A changed nonempty binding is potentially used when its decoded spelling occurs anywhere in an unknown value. A changed default binding is conservatively relevant to every nonempty unknown value. Bound/unbound state matters. This substring superset intentionally covers unary, multiple-colon, digit/dot/hyphen, Unicode and entity forms without guessing a QName-list grammar or allocating all possible suffix strings. A conservative false identity result uses the existing collision/reconciliation path. It creates no new syntax refusal, retry, namespace policy or Source allowance. Full relocation closure, paragraph orphan matching, property/Field guards and original first-error/publication rules stay unchanged.

Effective meanings are not raw declaration-list representations. Preserve implicit xml binding to the standard XML namespace whether its permitted explicit declaration is present, and absent versus empty default declaration equivalence. Unprefixed attributes have no default namespace. These are existing XML meanings, not a parser-admission change. Mandatory validation of illegal bindings remains with its existing owner. Primary reference: [W3C Namespaces in XML 1.0, sections3 and6.2](https://www.w3.org/TR/REC-xml-names/).

The root-only helper parses the same actual left/right source trees in the stated order, finds actual spans and uses current scopes and decoded values. No model/source normalization, public API, source file/module, cache, format, owner field, generic or budget is added. Changed-prefix-count times value scanning and temporary storage are real unmeasured costs, subject to the existing resource and final performance/memory obligations. No speed/RSS result follows from finite bounds.

Keep every existing root discriminator and the corrected actual r-binding setup. Add direct predicate challenges for expression and multiple-colon components, bound/unbound, Unicode/entity values, local-shadowing and genuinely unused prefix cases. Preserve effective implicit/explicit xml and absent/empty default positives. Exact endpoint bytes and unrelated namespace facts stay fixed. The affected runtime union is the extended root lib case plus the existing public root unrelated compare/append integration case, with a fresh two-artifact producer. Reuse the other42 actual outcomes only after exact source/branch/caller applicability. Refresh earned checks/strict lint, preserve every receipt and perform an independent affected implementation review. No full44 retry is implied.

HLD03/12 describe this precise root proof within the existing five-file impact list. Original45A/14G, Q28, legacy boundaries, two-family Word-save qualification, SDK2019/2021, current installed public artifacts, typing/packages/WASM/hash and final sprint union remain unchanged and pending where not actually qualified. The current owned worker must acknowledge/copy this amended contract before source edits. Existing claim/Base history stays fixed. This amendment grants only that separate implementation phase, not a runtime pass, public handoff or Done transition.

## No-op observation and CLI publication stages, technical clarification

The Read/list/no-op consumer row retains exact source members and actual IDs
for its named story_revisions, Python revisions and CLI listing queries. A
zero-selected resolver must preserve its immediate opened receiver, note
markers and source file. This does not replace the separate existing CLI row:
a successful count, including zero, follows ordinary save/publication.

For the closed five-member pending-orphan fixture, compare that CLI output
against an independent no-action Native open and to_bytes_for_path publication
of the SAME raw input for the SAME output target, prepared before invoking the
CLI resolver. Keep the actual CLI input unchanged. Guard every original raw
non-metadata part against that baseline, including exact main and note bytes.
Compare complete output and baseline part inventories/bytes, content types,
root relationships and every part relationship through existing observers.
No revision method may construct the baseline. An arbitrary ignored-member
list, rewritten actual output or serialization shim is not an oracle.

This reconciles existing observation stages rather than granting a preservation
exception. Missing default styles are materialized by the unchanged pre-F287
ordinary serializer, with its override and relationship. The independent
baseline must account for that exact existing path, not waive further changes.
Any original raw-part mutation or output delta from the independent complete
publication baseline remains a failure. Read/list source retention and all
original45A/14G requirements remain. The failed raw-stage comparison, two
zero-resolution diagnostic outputs and their limits stay recorded separately.
No product behavior, API, dependency, resource budget, legacy inference,
customer hold or final qualification changes. The separate classifier report
is .claude/reviews/F-X287-cli-noop-classification-pass-1.md. Actual source proof
and diagnostic facts are not a passing local CLI case.

## Local integration checkpoint, final acceptance pending

The approved implementation is reviewed for local integration at the unchanged
claim Base 2dc117a76f24720125e759b9647a9c86ff240a0f. The technical C1, D5 and C2
contracts and all 59 original crosswalk rows remain unchanged. Preparation-stage
wording above records its historical stage and does not override this checkpoint.
Status remains approved, with the feature in progress and final acceptance due.

Actual local evidence composes 44 unique Native regressions from applicable
v6/v7 observations and the two affected v8 cases, 14 installed Python cases from
P3's 12 passes plus P4's two corrected cases, and three configured CLI cases from
P4's two passes plus P5's affected case. P5 also passes the distinct no-env OPC
forward invocation and strict all-target/all-feature CLI Clippy. Native Clippy,
Native/binding all-feature check and format checks pass at their stated sources.
No unchanged case was rerun for paperwork. Earlier compile, fixture, semantic
and recorder failures remain failed receipts with explicit successor applicability.

Independent source microscope pass5 and applicable carrier/transport/C2 reviews
report zero defects and zero smells at their exact scopes. The ordinary DEV
wheel is 3bc8f08c599dcdf10a4fd286cda6419294019d90e4cc5573f82d677596be309d,
with native b39e29292035633a6d2ba5458bdb32768f0530e9d4be34f3c91de3b8188a5068.
Its full 4440 build-source/resource map remains historical. Later uncompiled
carrier and approved-plan metadata changes are separately mapped, not falsely
equal to that old complete tree. Source, tools, actual imports, RECORD, binaries,
commands and per-case outcomes are retained in the scoped receipt and progress.

Final integration still requires the approved newly produced two-family Word
save/reopen campaign, maximum 37-character names, current same-input public
consumers, SDK3.0.1 Office2019/Office2021 with MaxErrors0, original 45A/14G
qualification and the separate Q-A430-28 boundary. Whole installed Python3.9/3.12
typing/stubs, workspace/source/resource and error qualification, package/archive
and README/docs, WASM, deterministic hash/pixel/oracle corpora, supply-chain
and applicable hosted/native strict compatibility proof remain in the final
sprint union. No worker delivery ledger, completed status or issue closure is
authorized here. Q-S961-02 and all retained legacy failure/hold dispositions stay.

## INT clarification, canonical failure remediation, 2026-11-12

Recorded by the claude INT from the root cause investigation of the F-X287 canonical failures (`~/rdocx-temp-custody-20261112/s961-f287-rc-1`, RESULT.json and candidate diffs), routed to claude under Q-S961-INT-30. No user decision changes.

**Regressions to repair.** Two outputs of the integrated source break this plan:
- `rewrite_note_marker_pair` now closes the namespace scope of an endpoint it renames in place, so a renamed legacy pair in a paragraph that holds an existing revision loses source identity and the comparison refuses. This breaks line 30 (legacy inputs with intact B/N keep their behaviour) and line 96 (the rewrite touches only its own endpoints). Line 127 asks for scope closure only on relocation. The repair closes the scope on relocation only.
- `project_resolved_note_tombstones` still returns early unless a custody unit holds revisions, so when unrelated note work keeps the new pairs pending they reach the comparison postcondition as raw items and the comparison refuses. This breaks lines 90 to 92 and A287-8. The repair gates the projection on the global pending observation of line 90.

**Fixtures.** The no-environment fallbacks of `fx287_actual_legacy_nonempty_interval_safe_accept_and_unrelated_compare` and the CLI `fx287_cli_numeric_noop_and_date_preserve_immediate_input` edit through a route that re-serializes the main part, which changes held source identity regardless of note custody. They are repaired to edit the raw fixture. The configured Word input run, set through `RDOCX_FX287_ACTUAL_A`, keeps its route and stays a separately recorded run.

**Stale pins.** `issue430_comparison_note_paragraph_can_be_empty` expects the legacy marker name, and the fresh producer is V1 only (lines 39 and 115). `issue430_body_reference_split_keeps_unique_ids_and_exact_surrounding_payload` expects two copies of a foreign wrapper attribute. Under Q-S961-INT-29 three is correct, and the citation is corrected here. The reference segment of a split wrapper is a segment of the source insertion or deletion wrapper, inside which line 44 places the endpoints, and copying its header is what keeps the namespace closure line 46 requires. A freshly minted `w:` wrapper would leave an aliased run prefix unbound. The writer split records this rule: every segment of a split source wrapper, the reference segment included, carries the source wrapper's header. The first non-reference segment keeps the source `w:id`, and the reference segment and every later segment receive a fresh one.

## INT amendment, Q-S961-INT-3193 and Q-S961-INT-3194

Generated V1 pending B markers keep the existing placement inside their revision. An imported paragraph-level V1 B pair can also enclose one actual qualified insertion or deletion wrapper containing exactly one admitted reference-only run. The marker keeps Paragraph placement. Its existing reference-site proof uses the actual same paragraph, exact revision span, run and current owner. Unselected pending intervals re-establish that proof over the current source rather than comparing an obsolete offset. Legacy marker admission, the all-reference census and typed refusal remain unchanged.

The actual Word-saved create and remove inputs reproduced the old public refusal. The focused regression reproduced that refusal and its malformed partner passed on the old reader. The corrected reader passed the twelve affected cases and resolved the twelve actual Word-saved selections. Every result reopened without revisions, and both SDK versions report zero errors. The three selectors produced identical package payloads within each of the four family and decision groups. Word opened, saved and reopened the four representative outputs. It added an empty special-note part to create-reject without adding a normal owner or reference. The original CLI create-reject package still omits the part as its original provenance requires.
