# F-X287, preparatory source readiness, pass 1

This is a bounded read-only implementation-preparation report. It is not a microscope verdict on an unwritten implementation, design approval, feature claim, execution lease or acceptance result. No product import, test, compiler, oracle, native application or timing ran. Only this report was written.

## Current authority and scope

Canonical HEAD is `48ec70944dd707f6d2b100ebce57c17c78e9a7c7`. F-X287 is pending in CURRENT_SPRINT and BACKLOG, with completed F-X272a as its unchanged dependency (`docs/sprints/CURRENT_SPRINT.md:27`, `docs/sprints/BACKLOG.md:844`, `:869`). No `.claude/scratch/F-X287-progress.md` exists yet. The unrelated historical F-287 record is not F-X287 authority. Root owns the source lanes, including ongoing F309 work. This report grants no third writer.

The complete approved plan `.claude/plans/F-X287-design.md` hashes to `c6d2c465e0f8b19d70090a10ed095a4eb3617e7736804c99cf50133b05aa5296`. Its final approval section overrides historical proposal-stage wording. Q-S961-02 selects future-output durable custody and operation-specific safe legacy behavior. It does not justify blanket old-file refusal, inferred orphan ownership or turning old failures into passes. All45 A430 rows and14 G430 rows embedded in the plan compare literally equal to the provider plan. Q-A430-28 remains independent and unproved.

Current production hashes inspected:

| Path | SHA256 |
|---|---|
| crates/rdocx/src/comparison.rs | f5cf4145f3b61714972e722b39c547d98e4f72fb355874928584a62fbb8eafc8 |
| crates/rdocx/src/revision.rs | 445006b2a4ebe7e5b1a3da0b3c3a9cead37f482adefe164eedcf737a3a855ad2 |
| crates/rdocx/src/document.rs | 4ad66e8917ea02c2ec13c5e21569b27d1681a8eaf4dd8b274d5e045c58589f40 |

These pins describe canonical source now. A future worker must revalidate its actual claim Base and integrated F309 changes rather than treating the older design line map as an implementation snapshot.

## Concrete production seams

### Decoder, inventory and physical association

`crates/rdocx/src/comparison.rs:4473` NoteMarker currently stores legacy token, PART bits, family, part, whole span, paragraph, pair ID and optional owner/reference. It has no format version, definition-presence bits, emitted-owner provenance or separately removable endpoint spans. `note_marker_name:4497` recognizes only `_rdocxCmpNoteF<token>P<po><pe><B|N>`. The existing token allocator already enforces the nine-decimal-digit bound at`:828`.

`note_markers:4523` is the actual shared reader. It uses qualified Word names, the real admitted paragraph inventory and modeled ancestor paths. It currently requires an adjacent, physically empty start/end pair, validates unique pair/name occurrence, accepts N in its first actual normal-note paragraph, and refuses B inside a revision at`:4643`. These rules explain why simply adding a V1 string decoder cannot implement the approved interval contract.

The approved reader extension needs the two real formats, separate endpoints/payload, exact known V1 syntax and exact reference-wrapper interval admission. Safe legacy B directly inside the observed modeled body revision needs its approved read-role extension without gaining an owner. Unknown or opaque marker names remain under current preservation rules. Positively decoded inconsistent known-format markers must refuse, not silently downgrade to ordinary bookmarks.

`FootnoteReferenceSite:4211` and `footnote_reference_sites:4219` already inventory actual qualified reference targets, run, paragraph and nearest admitted revision across current supported reference stories. Add the precise reference-element range to this transient inventory only as needed for isolation/binding. The element's CURRENT id resolves through actual FootnotePart ownership. No token, author/date, adjacency, emitted O or numeric proximity can replace that physical proof.

`validate_footnote_custody:4738` currently pairs B/N by token, checks matching PART bits and actual owner/reference coherence, prevents duplicate owner claims, collects ALL actual note and reference revision metadata, rejects mixed directions and refuses partial scopes. At`:4805`, N loss deliberately leaves owner=None. Preserve that legacy rule. V1 positive owner binding must be an explicit separate path, using the qualified nonempty reference-only interval and full current-reference closure, including references outside the interval. N, when present, must agree in token/P/D/O and actual normal definition. Collapsed, multi-target, overlapping, unmatched or unsupported intervals cannot grant topology authority.

The planned private bind_versioned_note_marker and footnote_work_pending helpers do not yet exist. Their signatures in the plan are proposed private seams, not callable public APIs or recovered historical functions.

### Actual definition provenance and producer placement

`compare_footnote_parts:5511` obtains prepared left/right parts and actual normal-definition maps. Added/removed IDs are computed by map membership at`:5550`, while common IDs use ordinary note-content comparison. These real before/after maps are where D01/D10 must originate. Existing `left.is_some()/right.is_some()` arguments are PART bits and cannot serve as definition presence. A common originally unused owner must not acquire D01 just because it receives a new reference or inserted-looking text.

The existing topology loop emits N at`:5677` and B at`:5703`, using `note_bookmark:5423`. That helper currently returns adjacent empty endpoints. `bind_note_reference_revisions:5876` groups actual reference runs by their admitted insertion/deletion wrapper and currently inserts the empty B before the new wrapper, then copies the full reference run into it. V1 needs separately placeable start/end around exactly one actual reference-only run INSIDE the admitted reference wrapper. It must not enclose visible text or other references. Existing mixed runs require source-preserving isolation of the selected reference at its original position, retaining rPr, run attributes, namespace closure and all other children. The precise selected element span is necessary to avoid copying unrelated payload into custody.

The producer must emit the approved canonical P/D/O name, not a guessed fresh grammar. O is eight uppercase hex digits of emitted i32 provenance, never a current lookup. Signed normal IDs remain governed by actual omitted/explicit-normal type classification. D00/D11 do not become fresh topology output. The37-character maximum is arithmetic until actual named qualification is performed.

`verify_footnote_destination:5993` resolves the newly built candidate in both directions as part of comparison postconditions. The producer, reader, resolver and retirement changes therefore need a coherent implementation. Emitting V1 before its reader/settlement understands it would not be a successful public comparison repair.

### Resolution, destructive proof and cleanup

All Native all/author/date/id entry points at `crates/rdocx/src/revision.rs:420` converge on `resolve_revisions_with_note_publication:479`. It clones/prepares the candidate, validates custody against the actual scope, renders body revisions, removes positively selected whole definitions before generic note rendering, settles custody, reopens and commits once at`:657` through`:684`. Keep actual resolved-element counts and immediate-input atomicity. Token identity remains unrelated to current revision IDs.

`remove_selected_footnote_definitions` at `comparison.rs:4913` currently uses selected direction and bound owner. The V1 path must additionally require the approved destination-absent D proof, full actual selected closure and no surviving live reference before whole-definition retirement. Retained-note ordinary rendering still reaches `revision.rs:2718`'s final-paragraph guard. Do not remove that guard or use a whole-insertion heuristic to make rejection pass.

`retire_note_markers:5032` currently drains marker.span. This is safe only for the old empty-pair span. V1 retirement must drain its own start/end elements and preserve the payload. `rewrite_note_marker_pair:5227` currently scans bookmarks within that whole span and constructs a legacy name. It must preserve the actual version/payload fields and rewrite only its own endpoints, without rewriting an unrelated nested bookmark. `reconcile_footnote_custody_inputs:5299` calls that rewrite for identity matching and collisions. Preserve its exact ownerNone matched-paragraph proof and nonmatching collision remap while carrying the complete versioned payload.

### Independent lifetime and completed-input retirement

`settle_footnote_custody:4973` returns early when supplied units have no revisions. Its pending/open facts at`:5014` come only from those units. A legacy orphan B has no associated revisions, so pending real note work can be invisible. Once another bound unit settles, all supplied token markers may retire. `retire_completed_footnote_inputs:5408` also uses unit-local revision state, after an unchanged-footnotes-XML early return. These are separate lifetime seams from positive V1 association.

The approved transient before/after pending-work observation must inspect actual admitted normal-note revisions and actual reference-wrapper revisions. Existing `FootnotePart::of:4055`, actual reference sites and `XmlTree::qualify_note_revisions` at `revision.rs:1468` supply its inputs. It must not bind orphan tokens, count opaque/special lookalikes, or let an unrelated body revision prolong note custody. While real note work remains, open/tombstone markers retain their PART votes. A newly settled part retires recognized endpoints once. A part already completed on entry keeps imported completed markers untouched until the established affected owner/part mutation. These distinctions need actual source-state tests, not global-any-revision scanning.

`preflight_footnote_inputs:4413`, unowned-record predicates, retained shell comparison, selected relationship cleanup and settings/part removal remain independent mandatory policies. Do not substitute successful SDK parsing or model equality for exact special/opaque/unused/relationship/settings outcomes.

## Actual Native, Python and CLI consumers

| Consumer | Current callable and publication boundary |
|---|---|
| Native compare | comparison.rs1117 compare and1127 compare_with_options stage actual comparison inputs, retire completed inputs, reconcile custody, then preflight. The existing F291 word-emission repair and F292 source behavior are present at this canonical Base and must remain intact. |
| Native resolve/list | revision.rs420-457 all/author/date/id methods, shared resolver479 and actual story revision inventory. No new token selector or result type. |
| Python compare | crates/rdocx-py/src/document.rs14939 clones a candidate, calls compare_with_options, compares actual serialized before/after, and uses Conservative publication only on a real change. |
| Python resolution | document.rs17019-17074 delegates through counted_mutation12829. Actual count0 leaves publication unchanged, count>0 prepares/commits/installs. Errors occur before that publication. Keep held/fresh/serial/cache behavior tied to these real routes. |
| CLI compare | crates/rdocx-cli/src/commands.rs1990 opens both inputs, calls the normal comparison route and publishes only successful output. |
| CLI resolution | commands.rs1814 validates selectors, dispatches real Native all/id/author/date methods, then publishes at1850. Refusal must preserve an existing sentinel or leave a fresh output absent, with actual stderr/count policy retained. |

No binding, stub or CLI signature expansion is needed. Actual installed Python and CLI evidence is still required after implementation, not inferred from this caller map.

## Retained observations and their limits

A/B/C saved outputs were rehashed during this read-only preparation and match the canonical plan:

| Saved output under notes/native-carrier-facts-1/probe-inputs | Actual SHA256 | Retained producer fact |
|---|---|---|
| A-word-saved.docx | 794a4c435ca5df8fd0df57b06afc97bad06c57ffebf1114509fd174f9fb91a14 | Legacy name,42-byte reference-only interval retained inside insertion, N lost. |
| B-word-saved.docx | 0de5a49f0c8aba19780b5bdd5a6a2a5b3e5423a45ba4c902dd06e34ef4b4d04d |29-character V1 name and same interval retained, N lost. |
| C-word-saved.docx | dcdb7acc7c78ab418eeaf46d9df72c9be25c535b1c3d1b584831261bf9fbbea4 | Actual prepared owner9 becomes current2 while O00000009 remains. Physical containment, not O, binds current2. |

The A/B report's earlier statement that note renumbering was unobserved is historical to that A/B phase. C's distinct retained report closes that specific producer fact. It does not close max37, other layouts/selectors, mixed-author settlement, product emission or resolution. These were manually prepared design-fact inputs saved by Word16.114.4(26110224), with retained SDK3.0.1 Office2019/2021 all-zero raw results. No new native or SDK action ran here.

The four actual legacy input hashes in notes/NATIVE_INPUT_IDENTITIES.json also match. Their old RC3 failures and successful partial actions remain historical evidence at native-middle-rc3-runtime-probe-1 and native-mixed-rc3-runtime-probe-1. Do not call them current-source reruns or final new-output qualification. The legacy ambiguity JSON remains an unexecuted alternate-history information argument, not an admitted pair of product histories or a theorem that all recovery is impossible.

## Minimal implementation-entry discriminators

These are source-supported candidates for the next claimed worker, not tests executed or guaranteed admitted by this report. Batch them with successful preludes and preserve any premise failure separately.

1. **Forward producer shape RED.** Extend `integration_test.rs:37156 issue430_comparison_inserts_a_middle_paragraph_with_a_new_footnote` using its exact successful public comparison, full destinations and preserved payment/normal1. Then require D01 from actual original/edited definition membership, matching V1 B/N, and the nonempty B interval around exactly one reference-only run inside its actual wrapper. Current note_bookmark emits only legacy empty pairs, so the shape assertion is a direct old-source discriminator after semantic compare success. Add the removal/D10 route through the existing sole-note removal carrier rather than inferring symmetry.
2. **Independent lifetime RED.** Extend the actual normalized-unit/fixture carriers (`integration_test.rs:37088`, `:37386`) with one intact A unit and one admitted legacy orphan B direct-paragraph pair plus real pending B note/reference revisions and valid owner references. Resolve only A using the real author/id selector. Prove successful A resolution, surviving B revisions and B marker/PART retention immediately and after reopen. Current unit-local pending logic provides the causal expected failure. This controlled old-source prelude avoids letting the already-known wrapped-B guard hide the lifetime assertion. Do not call the fixture admitted until actual public opening/validation/resolution succeeds.
3. **Different ownership discriminator.** Construct an actual valid originally unused normal owner in the original and retain that same owner in edited input while adding its reference/changing its note content through an accepted comparison. Require no new D01 and no destructive baseline-absence inference. Use actual prepared before/after maps, full source/model/member destinations and a preserved ordinary final-paragraph refusal. A more aggressive emptied/all-inserted near-twin still needs its own successful admission. The unexecuted ambiguity witness is not that admission. This rejects guessing D from current all-inserted appearance.
4. **Physical and retirement controls.** Source-derived C-like O9/current2 must resolve by actual enclosed reference and actual relationship owner. Pair it with surviving N mismatch, collapsed/multiple/overlapping target, extra live/unselected reference, alias/opaque and mixed-run controls. Endpoint-only retirement must leave the reference and unrelated ordinary bookmarks byte-exact. A pure legacy orphan still has ownerNone and safe-operation requirements. These are bounded contract discriminators, not a Cartesian native campaign.

Existing preservation carriers include partial/mixed creation lifetime at integration_test.rs37694/37756, unrelated edits37831, imported completed markers37995, ambiguous custody38037, byte-determined lifetime38218, unused/special preservation38669, atomic missing-owner38819, partial-date38934 and actual orphan/no-dangling controls39210/39227. They provide actual existing factories and policies. They do not remove the need for fresh implementation evidence.

## Worker obligations and unresolved facts

There is no new material user choice identified. The remaining work is technical proof inside the approved contract: exact interval parser/namespace/attribute closure, mixed-run isolation, actual source D derivation, full reference selection, safe legacy wrapped-B role, tombstone transitions and endpoint-only cleanup, both author orders, zero/open/completed state and immediate-action atomicity. Failure of a proposed prelude is a concrete fixture/admission problem to report, not authority to broaden grammar or waive the final mark rule.

The next worker must preserve the literal original45A/14G union, independent Q28 exception and old failed receipts, introduce the intentional V1 output change in its own labeled reviewed commit, and update exactly HLD03/04/10/12/14 before freeze. Actual new-output Word save/reopen, current public selectors and CLI, both native families, max37 and exact SDK3.0.1 Office2019/2021 all-error results remain final differential obligations. Current source/model/private Field/Source/resource/error/held and package checks remain mandatory. No extra native campaign, blanket refusal, custom provenance part, new API/module/cache or performance policy is proposed.

This report ends the readiness phase. Implementation must wait for Root's actual claim, exclusive source lease and current Base reconciliation.
