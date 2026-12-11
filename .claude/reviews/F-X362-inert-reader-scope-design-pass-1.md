# F-X362 inert reader-scope design assessment, pass 1

## Verdict and independence

Counts: 0 defects, 0 smells, 1 nitpick.

The bounded candidate has a coherent inert physical-input observation and conservative invalidation rule. Correct N1 in the caller inventory before treating that inventory as complete. This report grants no Source implementation, runtime, reuse, sufficient-domain or story approval.

I am the actual independent reviewer contract_362_fresh. I previously reviewed F362 lower read identity and necessary Native pairing, and have no F362 Source authorship. Those earlier reviews are attributed providers, not independent proof of this new candidate. This is a private preapproval design assessment, not a formal in-progress microscope or full F362 contract review.

## Frozen inputs and procedure

Canonical branch is sprint/s96.1 at eb59799df08a099739bd47a32a7477be2d29dd5a. The frozen INPUTS.json is /private/tmp/s961-unit-scope-candidate-review-input1/INPUTS.json, SHA256 b848e0c2a568daf65a71dba01b7fa11c63610a54908d51e3a179fc509b78d877. I authenticated all 120003 file pins before the audit and again immediately before writing this report. Both report exceptions were excluded by that manifest. The unrelated private353 work was outside my access and assessment.

I read repository process and review instructions, the current sole F362 plan and relevant HLD contract, and all three readiness packets. Their manifest hashes are:

- Sufficient domain: 863e17f4b1935401af08cb8bd4b12be04cb13a526c4dc86e9f7f50455f99df97.
- Reader-scope seam: 6652dfd1be05bd911a5f86b6401ee5d8f3a6bb6f5d7bff3d6503a8e5a2ffd0b5.
- Candidate: 0c1a237f22893fd75d32bc15cdc7e4c743c7baec8f64470adb1fb366f168d28c.

I authenticated their actual manifest members using their supplied size and hash schema. The finite CATALOG.json hash is 9fb9ce6f584600a8363f751f6202d559dc5e08c2ea26ecc86961bc5a2099de9f. Current lower document.rs is a0b8a5a05c6db738876520a75eb6a749af2cc9a137474e60af74846386aac462. Native fff376cb, template 898fc968, text 3a6974cf and Field 3057acc0 remain the frozen current inputs.

No executable was run and no target output was modified. Archived artifact bytes were read for authentication. The candidate is unimplemented and all 33 proposed rows are unexecuted. I changed only this report.

## Finding

### N1, correct the direct planner caller inventory

/private/tmp/s961-f362-reader-scope-candidate-readiness1/RECIPE.md:18 says the planner has two actual existing consumers. In /private/tmp/s961-f362-effects-current1/tree/crates/rdocx-oxml/src/document.rs there are four direct production call sites: prepare_part at:8632, plan_original_capture_records at:8925, admit_reader_source at:9314 and admit_actual_field_reader at:9410. The direct qualifier used for control property measurement at:5233 is a separate incomplete observation path.

The recipe covers prepare_part later at:22, and the candidate does not add authority to Field reads. Nevertheless, its explicit finite caller count is inaccurate and omits the actual Field planner consumer from that inventory. Correct the count and enumerate all four, including the distinction between complete fragment input and whole-document installation. Retain immutable historical packets and record the correction in the next owned design amendment. No Source repair is indicated by this nitpick.

## Mechanism assessment

Source citations below refer to /private/tmp/s961-f362-effects-current1/tree unless otherwise stated.

The sole ConstructorFailures literal initializer in crates/rdocx-oxml/src/document.rs:4134 can initialize the optional primitive to None. Direct qualification alone therefore cannot mint a complete negative. The proposed complete observation belongs in plan_capture_with_context at:8936. Its existing Reader obtains one event at:8967, and its event match begins at:8970. The main Reader is not advanced by a subtree helper. The helper at:9032 only borrows its remaining bytes. Raw, discarded and unconstructed classification changes accounting, not complete token consumption. Observing the event before classification therefore includes opaque, foreign and alternate-content descendants.

The raw consumer at crates/rdocx-oxml/src/placeholder.rs:4322 selects Start events with local name txbxContent before the subsequent exclusions and Word-prefix decisions. Empty elements do not enter that branch. The proposed QName.local_name comparison agrees with the first-colon suffix operation in crates/oxml-core/src/xml.rs:447 and matches_local_name at:455. I checked the actual quick-xml 0.41.0 QName implementation selected by Cargo.lock, rather than assuming namespace resolution or last-colon behavior. Comments, PI, CDATA and escaped text remain their ordinary non-Start events. Presence may conservatively include descendants the raw walker would later skip.

Committing Some only after EOF at document.rs:9249 and immediately before the sole successful return at:9254 preserves existing earlier errors. EOF success describes this planner input. It does not independently certify schema correctness, successful typed family parsing, model contents or complete package membership. Existing work admission after planning remains mandatory, including admit_original_capture_records at:9272 and the named-reader path at:9323. The candidate adds no new error or early refusal.

## Propagation and installation boundaries

with_original_offset at document.rs:3118 remaps original diagnostic coordinates without changing bytes, so preserving the observation is appropriate. after_insertion at:3140 has no inserted payload to inspect. Nonzero insertion must clear the observation, including namespace insertion through prepare_part at:8746 and synthetic document_block wrapping at:8790. Zero insertion preserves the exact-input observation while retaining the method's existing unrelated invalidations.

I checked additional Source construction and transformation paths rather than treating Arc sharing as sufficient. compose_sources at:7403 obtains admission for the actual selected pieces. close_source_namespaces at:7573 performs existing admission over the actual unchanged or newly assembled bytes. repeat_source at:8569 clones exact bytes and constructors but does not create successful read installation. The empty replacement branch at:8114 can retain constructors because replace_original_template_literals_in at placeholder.rs:4150 returns the original XML bytes when replacements are empty. Changed replacements obtain fresh admission. Prepared fragment constructors passed through admit_word_input_with_constructors retain their actual input association. None of these paths promotes fragment absence into whole-document lineage.

ScopedWordSource constructors at document.rs:5769 and admitted_word_source at:5779 are separate from ReturnedWordRead at:5372. The proposed field does not duplicate or expose the installation token. read_document_install at:7734 retains its actual parse, publication and guard order, with local guard acquisition before Source facts installation at:7780. A constructor observation can exist before any model read and remain after notes-family replacement. Failed reads can preserve an earlier installation. Legacy replacement and second joint reads retain their existing identity behavior. The mutable-model control demonstrates that a current token is not an immutable model, frame or permission certificate.

## Proposed evidence and cost

The catalog explicitly separates 21 admission rows, eight actual Source/installation rows and four propagation rows. Literal expected membership is independent of the candidate branch. Opaque and alternate-content admission rows are not claims of typed schema success. Existing refusal or an unreached setup is a premise gap, never Some(false) evidence. R06 and R07 may use the existing admitted identity fixture as disclosed, preserving the real family result and first error. Constructor facts must not be required to disappear merely because successful reader facts were replaced.

The proposed implementation adds an optional primitive to an existing allocation and one local Boolean. It adds a borrowed predicate to the existing event stream, with constant additional metadata space. Existing containing allocations may grow or padding may absorb the field. Actual old/new layout delta is unmeasured. The proposed actual-type measurements are appropriate and a copied proxy would not establish that delta. No allocator, timing, RSS, zero-cost or whole-program complexity result follows from these facts.

## Remaining boundaries and handback

The observed absence only describes physical Start-event membership in the exact completed planner input. It does not prove normalization cannot introduce a raw consumer, general Field cache readiness or effects, current Native model/frame/package correspondence, original failure priority, paid role/work eligibility or publication permission. The existing diagnostic 19-pass/6-fail results and pair/token declines remain diagnostics, not new sufficient-domain evidence. Hard physical202 and factory0, first-ingress qualification, current-source eligibility, strict checks, mutants, full API/story review and final gates remain pending as disclosed.

All input and Source ownership is returned to INT after this sole report. The unified freeze remains under Root control until both actual reports have been read and the shared pins reauthenticated. This pass ends here without remediation or a confirmation pass.
