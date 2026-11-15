# F-X364, code microscope, pass 1

**Reviewer**: Codex /root/contract_337, nonauthor of this implementation and its tests/campaign.
**Reviewed**: work/f-x364-codex, Base/HEAD f1f9cf4ad0dd349eaebae77510d080d03d46b49d, frozen three-file working diff,308insertions/2deletions. Full diff SHA256d15ffd0dfa44639fcc2a7bd6741b2aeca33e1e724e93806a01edaabb14bdc1b6.
**Verdict**: 0 defects, 1 smell, 0 nitpicks.

Audit-only. Only this report is written. No source, test, plan, HLD, status, Cargo, target, temporary file, preparation or commit changes. No held worktree or F340 worker is read. End this pass and return ownership to INT, with no remediation inside review.

## Defects

None. 0 defects.

## Smells

### S1, the formal regression does not exercise A1's exact registered772byte reproducer

The approved contract at `.claude/plans/F-X364-design.md:83` explicitly names the registered actual772byte plain public output plus only its leading signature, with physical spans, complete tag slices and marker discovery/replay. The new matrix at `crates/rdocx/src/document.rs:108747` constructs a different small paragraph/empty/table document. The discovery/replay regression at `crates/rdocx/src/document.rs:109012` constructs another shorter paragraph/opaque-child document. The other two tests construct child intervals and a small head/child/tail partition. None retains or constructs that exact772byte input.

The four formal assertions and155affected controls have real positive/negative evidence. They establish the coordinate rule on their actual inputs, but do not discharge the separate accepted reproducer. The local-coverage statement at `/private/tmp/rdocx-s961-f364-codex-evidence/REVIEW-SOURCE.md:21` groups A1 with covered criteria. The original772byte observer remains private historical evidence, and the separate prospective72public cases cannot substitute for the exact accepted-input assertion in this formal worker. INT confirmed no additional formal canonical replay receipt exists beyond these tests/controls.

Add the exact retained plain bytes and the same bytes with ONLY EFBBBF prepended to an existing test entrypoint. Assert independently located physical owner ranges and complete source slices, then actual marker discovery/replay without truncation, preserving the current checks. Retain genuine original-producer semantic RED and fixed canonical GREEN for that case, or report its precise unresolved boundary if it does not pass. Do not change the expected fixture or drop A1 to reuse the present pass count. Preserve existing4+155and6variant evidence at its actual applicability boundary. This is an existing F364A1 regression-coverage gap, not an observed defect in the three-line algorithm or a new product invariant.

## Nitpicks

None. 0 nitpicks.

## Frozen identities and process applicability

Read custody intake/prospective handovers, approved canonical/worker F364 contract, current worker progress and SOURCE-LEASE-ENDED.json, canonical workflow/microscope/verify guidance and generated adapters. AGENTS, CLAUDE, workflow, relevant commands and approved plan are identical between this worker and canonical. Approved plan SHA256c321b8e6af79b2b7c810f9e5603d4cb9d00ff3301e2bb2d56f6b49292c61591d remains authoritative.

Authenticated REVIEW-SOURCE.md0a2ea82dc3aacf365eb77178592ad75f87b68995328a4365d59da8cf1e5311dc. Manifest bd44a75817626c6eca982bc8d242cd8f410f0d3788bede25e08978e259ba6b57 authenticates all81evidence files. Independently checked all4998tracked-input hashes against worker bytes, manifest2d1e82675dae417f2dc36d88e1938a6bb6e3a07e5e4b6b809121d4241e0c64a3, and all358compile inputs, manifestcb838d89a5d18b5a40d0f04d34f8db973ef80357129945ab2f3620396e9c881b. Zero mismatches.

Final document5632a3b190578d1f88b436029683cabfd9fdc7d33e646191d64075b0afc73606 and both HLD hashes match the ended lease. Product-only.patch contains only the displacement calculation and translated start/end positions. No private F353/F362/F363 bridge, lower/Core/Field/Template change or controlled consumer variant ships. F340's newer canonical integration does not replace this worker's actual source/artifact context.

## Correctness, callers and Source boundaries

The production start becomes physical before child entry/exit checks and before namespace-owner recording. End becomes physical before Start/Empty/End span use. Displacement is calculated once for the exact input. Plain/interior FEFF contributes0, only an initial UTF8 signature contributes3. Given actual allocated input/read positions, this remains within original byte bounds. No byte normalization, character-count conversion or new public numeric contract is introduced.

Traced whole modeled-owner discovery, namespace_owners_from_spans, replay fallback and marker slices. Actual tag-started marker/snapshot/story_element_end readers remain relative. Producer-only correction fixes their source slices without compensating in the consumer. Existing namespace declarations, prefix/URI decoding, six modeled names, opacity distinctions and malformed-attribute behavior remain unchanged.

Inspected BodyBlockScan::empty_namespace_owner and namespace_span_proof, frame_namespace_spans, part_partition_matches, proved_namespace_spans and masked-query consumers. Closed-body coverage, actual head/child/tail bytes, root/body namespace contexts and staged/current models remain required. A child certificate subtracts physical child_start once. Part composition adds the physical cursor once. Head spans remain part-relative and tail spans tail-relative. Some(empty), unavailable proof and parser error stay distinct. Context mismatch, changed part, unsupported nested body and parser error do not become successful empty certificates. No read proof grants Source or writer permission.

The actual fixture constructor parses the complete part and empty frame, pairs actual parsed children with exact child byte buffers, and checks complete partition/context. It does not replace source ownership with equal-looking XML. Foreign/generated/sticky transport and other existing Source controls are represented in the applicable155test filter union. No new Source ingress, quota, cache/history edge, API, trait, generic, dependency, module or flag appears. Namespace vectors and staged publication/paid-output policy are unchanged.

HLD04/HLD10 implement the approved physical whole/child/frame/replay description with existing validation and authority boundaries intact. No schema/native application claim follows from model parse/reopen. No unrelated source or delivery record changes appear.

## Assertions and independent immutable replays

The direct test independently locates seven literal owner spans for each of12w/q/default, mark/plain and declaration combinations. Complete slices, Start/Empty/End, nested table/cell, multibyte text, interior FEFF and opaque payload are checked. Child cases cover empty gap, empty owner, one/many owners, exact physical containment and relative slicing, plus ineligible inner-body and malformed namespace controls. Actual frame/part/masked proofs check cached identity, changed actual child, context mismatch and foreign part. Replay and ordinary actual marked document mutation/save/reopen preserve exact raw z:keep bytes.

Independently replayed these retained immutable executables from the formal worker, with stdout/stderr captured in memory, RUST_MIN_STACK8388608 and no new files or target writes. Each executable's hash is identical before and after execution.

| Artifact | Actual independent outcome |
| --- | --- |
| Base2d659e2df481e7eb2b3dcef981ac8fe7f8427a1473613033494aa8a5b41ef368, fx364_ group |101,0passed/4failed. Direct/child/frame/discovery failures are semantic after plain controls, not compilation failures. |
| Restored c3a267fce47125f1b2a6bee53dd4e15d7d84cb48fc22505056187801b9e8af17, same group |0,4passed/0failed. |
| M5artifact28d2b377851c4a481166ee1fc13bff44c82413c3a9183ff0ca3405bb645606ca, whole and child tests |101,1passed/1failed. Correct emitted whole spans do not repair logical child-entry state. |
| M6artifactba0d99b374ad652ef44247390dfdbe918be9dd5851fbaf716e8a87f35f1a5bf3, frame/part/masked test |101,0passed/1failed. Actual double child rebasing is detected. |

Independently reconstructed all six full source variants in memory and matched every saved executed-source image/hash. M1omitstart0/4, M2omitend1/3, M3double0/4, M4force3plain0/4, M5wholePASS/childFAIL1/1 and M6consumer0/1 match actual receipts/logs. The controlled M6 consumer mutation is absent from final source. Exact restoration and a newly executed positive are recorded separately.

Authenticated12primary receipt/log pairs, actual child exits, unchanged before/after source manifests and executed artifact hashes. The155affected outcomes are distinct actual named tests with0failed/0ignored. They are a scoped filter union, not NativeAll or a whole suite. Strict all-target/all-feature Clippy and all-target check actually pass on current formal worker source. Formatting, prose,26adapters and diff checks pass. Historical private21lower-lint debt is not reused as formal qualification. Rust1.97.1, explicit worker manifest/cwd, locked/offline/jobs2, exclusive target and DEV/TESTopt1 are recorded. No performance/RSS or fresh native/oracle evidence is claimed.

## Remaining closure and handback

Correctness, contract scope, panic/bounds, namespace/XML preservation, relative rebasing, Source/refusal, callable consumers, structure and evidence provenance produced no additional finding. The sole smell is missing exact accepted A1 input coverage. Existing semantic passes remain valid on their actual fixtures.

The private72composition remains distinct from canonical4+155evidence. F363 must clear its own complete public/source gate after actual reviewed F364 integration, including its separately registered original-callback discriminator. This review grants no dependency completion, prepare, integration, status or final acceptance. All full Source/resource/binding/Python/schema/native/Word/hash49/CI/three-host/RSS/risk/sprint obligations remain pending.

Return sole worker ownership through INT. Do not remediate inside this pass.
