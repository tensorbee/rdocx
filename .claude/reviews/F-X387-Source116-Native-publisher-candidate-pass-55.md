# F-X387, Source116 Native publisher candidate, pass 55

**Reviewed**: Candidate2's affected successor to the scratch candidate reviewed in pass 54. One source image changes by 303 added lines and 40 removed lines, including four additive controls. The audit covers only Q2242 and Q2243 remediation and its interactions with actual publisher success, old errors, child transfer, rollback, work and None.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Basis and limits

The input directory is .claude/scratch/F-X387-Source116-Native-publisher-candidate2-20261203/. Citations below are relative to that directory unless another full path is stated. Read HANDOVER.md first and authenticated its 10404 bytes and SHA-256 c465290c193e5529501f0950702b59cd8743b836ef8b3eb79dc3d022a91403a4. Authenticated every member of the actual dictionary13 MANIFEST.json, SHA-256 85a8fc839b4e7a7551fe310171d6420e53f67759e311cddb11de9d3cb3188faa, and all five INPUT-PINS entries against their actual files.

comparison.CANDIDATE.rs is 4584471 bytes, SHA-256 5615e720a198d82beb4427aad6cd1df0628eb7771d676612889b0ee77c4f401f. comparison.BEFORE.rs is the immutable candidate1, 4568163 bytes, SHA-256 5618824dc65852b0056f20e045e0583f6b21eeff92d5e9e4ba1d87113a5b8509. Pass 54 is .claude/reviews/F-X387-Source116-Native-publisher-candidate-pass-54.md, SHA-256 59a23d796b955dcca2890e183bf08f9c69115e2f1993d3ccded5260b2d1e06b5. Its two findings retain Q-S961-INT-2242 and Q-S961-INT-2243 in this successor.

The pinned governing plan .claude/plans/F-X387-design.md is 1632033 bytes, SHA-256 53e2af1b4fd1ea464708ee0ab9cc3bc41d24e9df50cd9d3a6323dd47bcaaaf75. Its Source117 adoption at :12899 expressly separates the selected protection contract from this unadopted flat candidate and live source permission. Its actual-publication domain and once-only activation rules at :13032 onward, old-error and rollback timing at :13106 onward, and inactive/work obligations at :13116 govern this bounded assessment.

This is a source-only audit. Candidate2 and its four new controls are UNCOMPILED and UNRUN. No product source, canonical plan, progress, status, target, executable, controller or process was changed or queried. No compiler, formatter, product runtime or source-acceptance gate ran. This report is the only file written.

## Defects

None found in this affected successor.

### Q2242, actual path copying is fallible and rows remain whole

At comparison.CANDIDATE.rs:33595 the observer initializes its own numeric path vector, records its actual header, attempts fallible exact reservation at :33599 and records the resulting exposed capacity. Only successful reservation enters the actual source-path loop at :33604. Each copied entry is charged at its reached seat. The complete row is offered to the separate row-vector reservation only after that copy, at :33608. A path reservation failure sets observation.pending at :33617 without appending a partial row or manufacturing an empty successful path. The source metadata Arc is charged when actually copied and is dropped normally if no row survives.

The separate row-vector failure branch at comparison.CANDIDATE.rs:16884 preserves pending and appends no row. The two optional fault seats distinguish path reservation from row reservation without changing production source selection. Both faults are inside reached observation code. Inactive None does not visit them. The old output append and earlier source operations still precede this metadata collection, and no new Result propagates from it. Later old writer/source errors retain their existing order. Checked work failure does not choose changed publication or replace the old semantic result.

The whole control at comparison.CANDIDATE.rs:52612 constructs and captures a real physical run from an actual document. RunSource::capture at :26029 obtains its physical path from actual events, rather than a fabricated observation row. The test selects a real text fragment, proves the captured path is nonempty, obtains independent inactive output, then separately faults the path and row reservation seats. It requires identical output, pending, no partial rows, distinct reached path-entry/capacity work and fault consumption. An inactive call with the path fault still armed must preserve output and leave that fault untouched. These are inspected assertions and premises, not observed runtime outcomes.

### Q2243, changed publication survives unavailable detail storage

FieldPublicationObservationDisposition at comparison.CANDIDATE.rs:16787 retains changed, changed_pending and retained_pending as separate fixed facts. Its merge is independent per fact. Missing metadata marks the relevant pending category rather than assigning activation. needs_transfer includes all three, preserving retained-only missing proof without activating it.

The recorder at comparison.CANDIDATE.rs:30199 derives changed from the actual successful handback: nontrivial RunProperties publication, scalar action other than Retain, genuine whole instruction/form reason, or an already established completed child disposition. It sets the fixed changed fact before the first fallible detail reservation at :30216. A storage failure cannot erase that fact. Retain-only failure remains retained_pending. Missing policy/source proof is not used as an activation substitute. The unchanged successful terminal caller at :45076 records the compositor effect only after the old publish_run_source and policy sequence have completed. The whole-Field terminal caller at :45570 retains its actual publication reason and role sources.

record_field_execution at comparison.CANDIDATE.rs:30226 merges the incoming disposition into the destination before additional-size arithmetic or arena reservation. Either failure therefore preserves actual changed publication even when no entry or child summary can be stored. Checked relocation failures mark the corresponding pending category at :30253 and :30262. The second merge retains newly discovered pending state. A successful summary at :30272 stores the child's same disposition even for an empty child interval.

The actual tracked-result consumer at comparison.CANDIDATE.rs:47202 consumes this fixed disposition independently of its surviving-record reverse traversal. Invalid direct or child detail marks pending according to the actual action, without deriving changed from metadata availability. Its transfer condition at :47238 accepts either detailed rows or any disposition fact. Consequently a changed child with zero stored rows is forwarded, and a retained-only missing child remains available if another genuine publication later selects the enclosing scope. Existing source/role and policy validation remain separate. This candidate still has no final protection gate and this source trace is not an accepted protected-document result.

The operation mark and rollback at comparison.CANDIDATE.rs:30294 and :30305 snapshot and restore the entire fixed disposition together with effect length. Failed/discarded branches therefore cannot retain a new changed fact or clear a preexisting retained-only pending fact. The old policy rollback sequence remains unchanged after that extension. Actual failed-prefix work is not reset by this rollback.

## Smells

None found in the affected successor.

## Nitpicks

None found.

## Controls and preservation

The new whole control at comparison.CANDIDATE.rs:52652 invokes the real b-to-i compared_run_xml compositor through captured physical sources. It first requires actual rPrChange, then persistently faults effect storage and twice faults enclosing execution transfer. Each empty destination must still carry changed and changed_pending. A subsequent successful empty-range summary must retain that disposition. The test does not fabricate original Field proof and its absent source records remain None.

The contrast at comparison.CANDIDATE.rs:52686 executes a real equal-property Retain publisher with unavailable detail storage. It requires changed=false and retained_pending=true, including after a failed parent transfer. A later genuine b-to-i publication must set changed while preserving retained pending. Rollback must reproduce the exact earlier retained-only mark. This prevents the opposite error of activating every missing observation.

The old-error control at comparison.CANDIDATE.rs:52715 first demonstrates the actual nontrivial old compositor success for a retained attributed property root and edited absent root. It then invokes the actual later source publisher and compares active versus inactive old errors. It retains the specific old retained-attribute conflict, exact policy/effect mark and unconsumed success-effect fault. Thus a successful intermediate writer does not become a successful terminal publication when a later old operation fails.

Independently applied the complete forward and inverse unified patches in memory, without whole-string SequenceMatcher. They reproduce the exact candidate and restore the exact beforeimage. Removing only the candidate2 marked helper/test addition and its added leading blank separator restores the complete previous test module byte-for-byte. That module is 2350993 bytes with SHA-256 84b7859ee452c2d2441aa4ea9ab6fcae3cc7c0b10824f4b5a908eb03647f2654. The old277 test attributes, all prior assertions, fixtures, literals, comments and the four candidate1 controls remain exact. Four additions give281. The earlier Native17 body preservation remains transitive through the exact candidate1 beforeimage. These are static preservation results, not typechecking, test execution or successful outcomes for the historical Native17 failures.

Correctness, contract, failure-prefix work, pending and old-error priority, inactive behavior, changed/Retain separation, rollback, panic exposure in changed paths, test discrimination and structure produced no additional findings. Unchanged ordinary flat-arena policy/coordinate semantics were not reopened as a confirmation pass. No new trait, generic, module, Source permission, source parser or consumer gate is introduced by this remediation.

## Disposition

Q2242 and Q2243 are addressed at this bounded candidate source-review level. No new finding ID is allocated. This does not adopt the flat representation, grant live application or qualify an installed artifact. Root must separately assess adoption and exact application/source readiness before any granted compiler or runtime action.

Local run-payload coordinates still require real terminal copy/splice handback before final wrapper/ancestor use. The legal inline-control equal-signature OriginalCurrent retained-source path still needs concrete accounting before final consumer adoption. No generic row-envelope effect is fabricated for that path. Original header/context provider, normalizer, whole-conversion and paired-host gates, actual lower F358 interoperability and source-epoch reconciliation, complete original matrix, LOCAL/provider and final integrated acceptance remain outstanding. None of these is credited by the repaired failure metadata or by this clean review. This pass ends after writing this report.
