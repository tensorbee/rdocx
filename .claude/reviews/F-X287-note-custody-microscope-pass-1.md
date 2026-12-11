# F-X287, note custody microscope, pass 1

**Reviewed**: immutable v3 snapshot under `.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source`, against actual Git Base `2dc117a76f24720125e759b9647a9c86ff240a0f`. The240 declared inputs contain ten changed paths,2866 insertions and352 deletions: comparison, revision, existing Native/Python carriers, the approved plan copy and its five HLD files. This review does not audit the moving worker or any subsequent repair.

**Verdict**:7 defects,0 smells,0 nitpicks. Six findings concern production behavior or contract closure, and one concerns a failing test premise. No new runtime, build, import, native action or extraction was performed.

The approved plan is SHA256 `d87375777af4e0635b24bd8112407195c2181398eb9d5b533ddbf03b5998592b`. Its literal45A/14G rows remain exactly equal to the completed provider's59 source rows. Q29, the narrow Q-S961-02 destructive-legacy disposition and independent Q28 remain operative.

## Defects

### D1, paragraph endpoints may contain payload that endpoint retirement deletes

`.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source/crates/rdocx/src/comparison.rs:4796`

The children/interior-whitespace guard is inside `if root`. Non-root B and N endpoint elements receive the pairing checks but no equivalent payload check. For example, a recognized paragraph bookmarkStart can contain an opaque child, followed immediately by its bookmarkEnd. The recorded interval is empty between endpoints, but the start endpoint's own full range includes that child. Retirement at5833 and5847 drains that entire endpoint range. This can silently delete unmodelled payload rather than reject the inconsistent known endpoint. Endpoint relocation can likewise carry the child into what is required to be empty metadata.

This differs from the valid reference run BETWEEN two endpoints, which must survive, and from an unknown or opaque lookalike that must remain ordinary XML. Required discrimination is a recognized paragraph endpoint with its own nested child or nonwhitespace interior, paired with a valid nonempty B interval and opaque-name preservation. This is a static defect, not a newly executed failure.

### D2, N-lost positive owners bypass uniqueness enforcement

`.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source/crates/rdocx/src/comparison.rs:5204`

`owned_definitions` is updated only inside the surviving-N branch. Positive V1 ownership discovered from a contained current reference at5230 is never inserted when N is absent. Two disjoint V1 intervals with distinct tokens and pair ids can therefore bind the same actual normal definition without triggering the duplicate-owner refusal. Each then receives the same complete owner work. This violates the explicit unique-physical-owner predicate, including when only one of the competing units has N.

It also reaches real downstream consequences: selected definition retirement counts note revisions per unit at5337 before deduplicating owner ranges at5361, so accepting this inconsistent graph can inflate element counts. The existing multiple-runs-inside-one-interval control does not distinguish two separately valid intervals targeting one owner. No such new case was executed in this audit.

### D3, unchanged in-place reconciliation adds namespace declarations

`.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source/crates/rdocx/src/comparison.rs:6108`

The endpoint formatter always closes each endpoint as a standalone namespace-complete fragment. `reconcile_footnote_custody_inputs` calls it at6227 even when the matched token and pair id are already identical. An endpoint whose Word binding is inherited therefore gains a local declaration despite remaining in its original owner. This changes untouched custody/revision-bearing paragraph bytes before alignment. It breaks exact preservation and can turn an unrelated comparison into a protected-owner change or a different comparison alignment.

The immutable fixtures at integration_test.rs37831,37850 and38177 retain inherited-binding markers and perform unrelated changes. Their actual v3 errors are retained below. Actual native A also fails unrelated comparison. The source establishes the unnecessary in-place byte change. The retained logs do not contain a complete internal alignment trace for every downstream error, so this review does not assert that all five comparison failures have one exhaustively demonstrated cause. Namespace closure remains necessary for actual relocation, which is a different operation.

### D4, the no-live-reference guard precedes related-story resolution

`.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source/crates/rdocx/src/comparison.rs:5332`

The new guard checks every actual reference before removing a selected definition. Its caller in revision.rs632 executes after main-body rendering but BEFORE the related-story loop at641. Thus a fully selected reference in an admitted header or other related reference story is still physically present at the check, even though that same operation is about to remove it. The operation refuses instead of reaching the proven absent destination.

This is directly exercised by actual `fx287_related_container_loss_closes_namespace_and_resolves_root_collisions`: opening/listing reaches five revisions, then rejection fails at integration_test.rs41559 with `resolved note deletion retained a live reference`. The contract expressly includes related-story container loss. The final-paragraph guard still requires definition retirement before rendering the removed note owner, but this does not justify checking the reference graph before all selected reference publishers have run. No guard relaxation or inferred ownership is authorized.

### D5, root tombstone identity still compares the whole body

`.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source/crates/rdocx/src/comparison.rs:6199`

The ownerNone reconciliation path compares relative paragraph position and the entire `marker.paragraph` byte slice. For a MainBody marker, that range is the whole body, as assigned at4992. An unrelated paragraph edit or append therefore prevents matching an otherwise unchanged root pair. The collision branch then sees the existing token and reallocates its identity rather than preserving the exact completed metadata.

The adopted C1 rule explicitly requires qualified root role, part, full persisted identity and exact endpoint metadata, and forbids whole-body equality for this role. Existing root tests cover append followed by resolution, not unrelated comparison. A root pair with an unrelated edited body paragraph is the distinct missing discriminator. This finding is source-derived and unexecuted.

### D6, relocation into one paragraph reverses discovery order

`.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source/crates/rdocx/src/comparison.rs:5693`

Lost units are processed in discovery order at5591. For every unit choosing the same surviving paragraph, insertion again uses the paragraph opening or its pPr end. The second pair is inserted BEFORE the first, and subsequent pairs continue reversing the sequence. It can also prepend new metadata ahead of an existing pair at that boundary.

The C1 writer contract requires newly relocated independent pairs in captured source-discovery order, while preserving existing pairs' order and position. The root fallback inserts before sectPr and does not have this particular reversal. Zero/one/many imported root-pair coverage therefore does not prove the same-paragraph relocation case. Two lost selected/completed units sharing one surviving paragraph distinguish this bug without selecting any new custody role. No new runtime was performed.

### D7, completed-interval comparison replaces the main part with a fragment

`.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/source/crates/rdocx/tests/integration_test.rs:41622`

`unwrapped` and `completed_notes` are body and note-owner fragments returned by the local factory. Passing them to `issue430_replace_parts` stores them as the COMPLETE `/word/document.xml` and `/word/footnotes.xml` members at37540 and37543. Opening at37547 consequently raises `UnexpectedElement("w:p")` before the intended unrelated comparison at41627.

The actual completed-role/no-op prelude is distinct from this later invalid package premise. The observed failure does not show that the completed paragraph role is rejected by production. It leaves that comparison discriminator untested. The test must supply valid complete existing parts while preserving its intended current owner/work state, rather than broaden product parsing or count the setup error as semantic RED.

## Smells

Zero.

## Nitpicks

Zero.

## Actual v3 evidence and failure classification

Retained `native-green-3/RESULTS.json` records actual format0, scoped all-target check0 and build0. The exact integration collection contains35 unique cases. The child returned101 with28PASS/7FAIL/0ignored. Outer exit is1. Library and downstream phases did not run. Build success is not their runtime result.

All failure citations below refer to `.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-3/native-green-3/integration-tests.stdout`:

| Actual case | Raw location | Observation and bounded disposition |
|---|---|---|
| Actual legacy nonempty A |91 | Unrelated comparison refuses a changed protected paragraph. Its later safe Accept assertion was not reached. D3 identifies an in-place source-preservation defect on that route, without inventing a captured internal trace. |
| Completed interval |97 | `UnexpectedElement("w:p")` at the package helper. D7 is a fixture-premise failure. |
| Related container loss |102 | No-live-reference refusal before related reference rendering. Direct source ordering supports D4. |
| Imported Word-resolved markers |107 | Comparison reports duplicate bookmark id80. Actual regression retained, with no assertion that the available log proves its full internal alignment cause. |
| Prior custody, unrelated edit |112 | Existing revision-bearing paragraph is reported changed. Source preservation is affected by D3. |
| Terminal completed marker |117 | Comparison acceptance fails its edited-story postcondition. Actual failure retained, no endpoint/paragraph normalization permitted. |
| Token/id reservation |122 | Existing revision-bearing paragraph is reported changed. Actual regression retained, not a token-chronology waiver. |

The five original core semantic RED cases are among the actual28 passes: topology addition, sole removal, mixed reference run, independent pending lifetime and final unbound settlement. Their successful local results do not discharge the other failed rows, unsupported-role controls or final external gates. The actual originally-unused-definition producer control also passes. The unexecuted alternate-history ambiguity witness is not retroactively treated as an admitted product history.

## Six-aspect coverage and limits

- **Correctness**: D1 through D6 cover payload preservation, positive owner uniqueness, reconciliation, selected reference ordering and tombstone lifecycle. V1 decoding otherwise checks canonical token/hex/bit syntax and contradictions. O remains provenance, with binding through actual contained references and real relationship owners.
- **Contract**: no additional findings beyond the cited lifecycle/identity issues. Legacy naming alone does not reject. Unknown/opaque names remain outside positive custody. Real normal owners and complete reference closure remain required. All/author/date/id methods still use actual revision metadata, with partial selection refusal.
- **Panics**: zero additional findings. New source slices derive from parsed spans, attribute replacements check actual byte ranges and arithmetic, and staged publication roots validate source identity. Duplicate-owner rejection is still required by D2 even though range deletion itself deduplicates spans.
- **OOXML**: D1 and D3 concern endpoint grammar and namespace/source preservation. Root roles require the actual qualified main body and pre-sectPr boundary. No general parser admission, source allowance, nominal namespace policy, package feature or public XML API was changed. All five declared HLD files were inspected against the Base.
- **Tests**: D7 is an actual setup defect. Additional missing discriminators are identified with D1/D2/D5/D6. The35-case actual result is consumed without rerunning it. New Python carrier source was read, but it has no current installed execution in this packet. No CLI runtime or final qualification is inferred.
- **Structure**: zero findings. Concrete private payload/place/work structures and substantive helpers stay in existing files. No new module, dependency, trait, speculative generic, public callable or retained cache is introduced. Transient package-byte references and before/after unit facts do not supply guessed historical owner authority.

Shared callers inspected include actual Native compare preparation/reconciliation, all revision selectors through `resolve_revisions_with_note_publication`, normal/reference inventories, note cleanup and publication rebasing, plus existing Python counted mutation and CLI dispatch in the same pinned240-input map. Staging still precedes commit, so errors must preserve the immediate receiver. This review does not equate a successful local resolver with native/schema/public agreement.

## Immutable authentication

All517 files declared by Root's copy manifest matched their exact sizes and hashes. Its SHA256 is `93e44fc395b9162e18e1f4994e643c7c20269641f0bc95cf45b99fba4a1df6cb`. All245 frozen preparation members and all240 actual executed source pins matched. Frozen manifest SHA256 is `7f3e3c4804bfea71ba5fddd456c6cd9169a18746e332b3ca0fe0ec34bdd70aca`. Its original UNEXECUTED preparation status remains historical, with execution supplied separately by the actual receipts.

- Actual v3 controller `d15f185aaf85bd5e9d5e1a7a63b4ccad83d80ea7b3580d4c8bfb0fed87c6d150` and inputs `1ac291fdc6464d1e7767baed1d3a84d264677a6ee7eab06a991623a6c8385848`.
- Comparison source `1a1d6cfddd2da3d9e5b3bebd1675cb24456efd415b6aa0bd3e5c38764e7d7eaf`.
- Revision source `747f97e7817be5fc8e77e2c8d3d7f6159abc47231bdf5e031b43ea132ef54fac`.
- Integration source `ca37326c14b1c643c7efcf3ef2695e38152e0f070079af2f33ac92deadfca227`.
- Retained integration artifact `5bd45543ffb9f06aa425ea8c33007aa74476aaf73a1aa803e469c1b20299b92e`, from the actual successful Cargo compiler-artifact record. Retained library artifact `15e088fdad257233316e25071c30713bf55d44b86baa3e6e2e68fe3277b004e6`, built but unrun.
- RESULTS `48cda59c7442e819b53bcc15ee12935b2055b18729cd88145f8e9b4aa1a52c0c`. Integration stdout `538e12e64802bdfdb7accd829cad8d366181ea9cbfeb5f5183df4f914f748c53`.

The actual profile is ordinary opt-level0 DEV/test with debug assertions and overflow checks, locked/offline and the canonical8MiB test stack. Artifact build records are not optimized, performance or final-native evidence. This report remains about these immutable bytes even if the worker later repairs them.

## Pending acceptance

Every original failed receipt remains failed. Actual new-output Word-save middle/mixed families, maximum37-character preservation, both author orders and selector/lifetime/destination coverage, current installed Native/Python/CLI agreement, SDK3.0.1 Office2019/2021 all-errors, held/fresh/reopen, schema/package/settings/relationship closure, typing, WASM, hash/full and final sprint union remain due. Original45A/14G are not blanket passes. Q28 remains separate and unproved. This review does not complete F287, reset provider history or authorize a waiver.
