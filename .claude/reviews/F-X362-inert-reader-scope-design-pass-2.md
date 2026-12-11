# F-X362 inert reader-scope design assessment, pass 2

## Verdict

0 defects, 0 smells, 0 nitpicks. Pass 1 N1 is closed for the changed caller-inventory amendment.

I am the actual independent reviewer contract_362_fresh, with previous F362 review work and no F362 Source authorship. This is a bounded assessment of actual N1 remediation. It is not a confirmation of an unchanged clean pass, a formal implementation microscope or full F362 approval.

## Inputs and authentication

Canonical branch is sprint/s96.1 at d76601907b9284cfd463b5d6eb29e0577f22b425. The frozen input manifest is /private/tmp/s961-f362-reader-scope-review-input2/INPUTS.json, SHA256 b1293b1debe0e7e79e0cd489eecb0b6c125fb8b9ff8a6931652f3922da18177c. I independently authenticated all 114550 file pins before assessment and again immediately before writing this report. Unrelated private353 and active private357 work were excluded and not accessed.

I consumed my prior pass 1 report, SHA256 0adbe9a2947d9b0b16865fb35d3153dd94fb003ce93dc873097d84916721a777, retaining its independent provenance and applicable unchanged evidence. I read the current plan amendment at .claude/plans/F-X362-design.md:395 and the distinct readiness2 handover and correction patch.

The six-member readiness2 manifest is /private/tmp/s961-f362-reader-scope-candidate-readiness2/MANIFEST.json, SHA256 82daafcef3c85b7150b5530f3b48e1c24c942a75ba41c343e867c3854068a8e3. I authenticated all six members and all eight source/applicability pins. Corrected RECIPE.md is 388d85f82cd0c3b68fe9a2576fa746903a8d37b6574d347e799b77951000c0b5. Its stored before-image equals the original recipe exactly. The supplied correction patch reproduces the sole changed paragraph, with an exact inverse to that complete before-image. CATALOG.json and PINS.json remain byte-identical to readiness1.

## N1 reassessment

The corrected /private/tmp/s961-f362-reader-scope-candidate-readiness2/RECIPE.md:18 now names all four direct production calls to plan_capture_with_context. I traced each in /private/tmp/s961-f362-effects-current1/tree/crates/rdocx-oxml/src/document.rs: prepare_part at:8632, plan_original_capture_records at:8925, admit_reader_source at:9314 and admit_actual_field_reader at:9410. The separate direct qualify_constructor_failures path at:5233 does not complete the planner observation. The proposal still initializes its new field to None in the existing constructor initializer.

The correction explicitly limits complete observation to each actual planner input, including fragments. It does not equate any one call with whole-document installation. The canonical amendment at .claude/plans/F-X362-design.md:399 records the same distinction. This resolves the factual caller-count and inventory omission from N1 without adding a new abstraction or changing the predicate.

## Unchanged scope and limits

No Source, semantic, test, API or authority change occurred in this remediation. The pass 1 conclusions about complete Start-event observation, exact local-name semantics, success-only assignment, coordinate preservation, insertion invalidation and separate reader installation remain applicable to the unchanged pinned source and candidate. The proposed optional Boolean remains unimplemented. All 33 rows remain unexecuted, with 21 admission, eight installation and four propagation rows. A setup or admission refusal remains a premise gap, never negative-presence credit.

The observation grants no sufficient inventory certificate, normalization theorem, Field effect or cache readiness, Native frame/package/current-model permission, role, allowance, paid-work bypass or Source reuse. Actual old/new layout delta remains unmeasured. Hard physical202/factory0, first-ingress qualification, strict checks, mutants, full contract, formal and final gates remain pending. These disclosed limits are not findings in this bounded remediation assessment.

No executable was run and no target output was modified. Archived artifact bytes were read for authentication. I wrote only this report. All lease ownership is returned to INT for its independent report read and reauthentication. This pass ends without remediation, implementation authorization or a confirmation pass.
