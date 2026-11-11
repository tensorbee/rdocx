# F-X295 scalar-cell observation contract review, pass 1

Independent reviewer: s96_parallel_readiness. Proposal author: cell_picture_review. This reviewer did not author the candidate.

Verdict: **0 defects, 0 smells, 0 nits** within the bounded source-only observation contract. This is not implementation, API or cap approval, actual observer activation, a successful producer, a LOCAL provider gate or completion of F295. No product parser, serializer, Native callable, control, test, build, import, measurement or native application ran.

## Authenticated scope

Read the complete REPORT, HANDOFF, HOOK_ROSTER, failure record and manifest in `/private/tmp/s961-f295-scalar-cell-observation-contract-1`, the current F295 draft, retained finite-roster source input and review, and the actual named call paths and fixture bodies.

- Candidate MANIFEST SHA256: `1addf3c025b5da4a97bf6294862e2635a87c6e0f9526268516f824eb9bf41f3e`.
- Candidate REPORT SHA256: `d5fcc5b4dd3fe74b08396400ce48a6226561d3ce87de08f382dd627e286493f7`.
- Candidate SOURCE_PINS SHA256: `b5d60c9c0c673211420504194ee53e78faea0777cf683812b04cb5a9ff9f3109`.
- Current pinned F295 draft SHA256: `ea8b66bd48196d2cc8c972f7a2aee06ab304e23c897c855e26213c4a13aa7199`.

All five manifest members and all 17 external pins authenticate by exact SHA256 and length. These are filesystem/source checks, not new product observations. PREPARATION_FAILURE retains the author's actual prose-validator failure as a preparation failure without product credit. The proposed hook source and controller do not exist in this packet.

## 1. Debug API and visibility

**0 defects.** Candidate REPORT:15-27 explicitly proposes three new Rust functions with fixed signatures, rather than claiming an existing private API. Native observer state and carrier are `cfg(all(test, debug_assertions))`. Dependency writer hooks and their exported begin/end/pause functions are `cfg(debug_assertions)` with `doc(hidden)`. The existing OOXML module is public at `crates/rdocx-oxml/src/lib.rs:10`, and Native has a normal dependency on that crate at `crates/rdocx/Cargo.toml:38`. A debug dependency can therefore supply the proposed symbols without pretending that Native cfg(test) enables dependency cfg(test).

Nested begin refuses without reset, inactive end returns None, pause replacement returns its previous context, and checked counters invalidate unusable observations. The fixed eight-row ledger distinguishes unit, mode and caller-pause context, with separate entered/Ok/Err/unfinished columns. It retains no model, owner or per-operation history. API lifecycle, overflow, unfinished/unwind and debug-disabled/missing-symbol behavior still require actual implemented controls and producer proof. The packet accurately leaves all of those unperformed. A debug-only public surface is still an API proposal requiring adoption and applicable routing, as REPORT:23 and :98 state.

## 2. Actual writer units and outcomes

**0 defects.** `CT_Document::to_xml` and `to_xml_with_body_spans` call `write_part` in Whole mode at `crates/rdocx-oxml/src/document.rs:13981` and :13993. `body_frame_xml` calls Frame at :14074. The actual outer writer at :14008 calls the core emitter at :14015, then performs frame splitting or fallible root-declaration postprocessing at :14029-14038. An outer Err following a core Ok is consequently a real possible outcome, not an inconsistency to erase.

The emitter at :14042 performs resource admission at :14049, root-binding admission at :14050, actual root/background/body emission and the closing element at :14051-14065. Direct full-document Source producers also call this emitter at :6601 and :6665 after their own mandatory origin/model/field preflights. Hooking only the outer writer would omit those reached emitters. The proposal separately counts both nested units and correctly prohibits adding them as independent total work. Frame is not full-body emission. Child/standalone producers at :14086 and :14233 have distinct paths and remain outside these named totals.

REPORT:35 requires observing the original Result, including early question-mark exits, without a second serializer, new semantic getter, callback, error formatting or Source replay. REPORT:37 also leaves pre-emitter Source refusal work outside entered-writer counts. An ignored writer Err remains a reached Err. Actual implementation review must still verify exact expression/order preservation, scope guard behavior and every return/unwind path. No absent hook is treated as observed zero.

## 3. Pause contexts and live work

**0 defects.** Existing `without_staging_work` at `crates/rdocx/src/document.rs:8736-8745` changes the staging pause bit and, under test, uses the distinct A9 pause mechanism. `uncounted_scan` at :8647 pauses another body-block counter. Neither provides authority to suppress the proposed writer ledger.

There is genuine writer work inside the staging-paused reference at :28861-28894, including a public `to_xml_with_body_spans` call at :28878 whose Err is intentionally ignored by its existing caller. The fallback at :28900 and whole-writer fallback in `MainPartBlocks::serialize_in` at :11182 are additional real branches. Candidate REPORT:43-47 keeps the observer active and classifies caller-staging-paused entries instead of reporting zero, preserves the old counters' distinct semantics, and requires new observer pause cleanup on unwind without silently repairing unrelated old behavior. It correctly does not equate all unpaused work with primary work or all paused work with optional work.

## 4. Native named sites versus operation totals

**0 defects.** The scalar callable at `crates/rdocx/src/document.rs:40281-40342` actually clones before selecting a modeled cell, then writes the document, scans physical owners and routes each preceding or selected TableCell before final paragraph correspondence and checked snapshot. An invalid table selector at :40289-40292 occurs after the clone and before the direct writer. A late correspondence or paragraph-index refusal has a different executed prefix.

The clone observer names the real complete `clone_for_staging` constructor at :25205, not every implicit clone, payload byte or allocation. The direct writer tag at :40293 is a subset, not a replacement for the callee ledger. The first owner inventory at :40294 and the two scans in `modeled_main_cell_route` at :23158 and :23185 explain only that schedule. The final checked snapshot at :40332 can reach more source/writer/scan work. The packet explicitly declines an end-to-end 1+2r cap.

The proposed scanner measurements are tied to `read_resolved_event_into` and its actual success/error positions at :19420-19445, the real produced-owner pushes at :19514 and :19529, and ordinal-assignment visits at :19544. Structural fingerprinting, other scanner work and refused-before-return owners are not fabricated returned records. The counting and selection hooks at :23609 and :23462 count actual repeated helper visits, not unique cells or every traversal node. The candidate expressly leaves row/control/paragraph traversal, child writers, hashes, Eq, resources and implicit allocation outside any exhaustive claim at REPORT:67. This is compatible with the original broader F295 instrumentation debt rather than a silent substitute for it.

## 5. Source carriers, failure premises and sensitivity

**0 defects.** The ordinary source carrier retains the actual W3 construction at `crates/rdocx/src/document.rs:67109-67189`, including Document::new, the one cells/6 by6 table, the complete registry setup and existing empty paragraphs. Its new scalar target is distinguished from W3's existing `story_table_cell` call. The proposal prohibits favorable fills, reopen, resets or extra correctness warmups.

The second carrier is the existing nested-control/opaque fixture at :70130-70207. It has actual PAGE field text7, outer before, nested, outer after and tail, with the foreign opaque producer node preserved and actual scalar ordinals0 through4. The third carrier is the existing checked-correspondence refusal at :56737-56818, which establishes model order, actual checked error, callback0, retained model/source/sentinel and save/reopen outcomes. Their setup and observation histories are different and remain distinct. Late index and early selector cases preserve their different expected prefixes.

The internal writer-resource negative is explicitly not an admitted external input. Its cited existing iterative32-to33 table source at `crates/rdocx-oxml/src/document.rs:23018-23087` qualifies the32-table model and separately exercises the over-limit table writer. That existing test alone does not establish success of a new Native33-table clone/selection prefix. Candidate REPORT:76 explicitly requires that real prefix and canonical stack before granting writer-Err credit, retains earlier failure if reached, and forbids a stack allowance workaround. The exact Native setup remains to be frozen and reviewed, not source-implied PASS.

The proposed extra-real-clone and extra-real-writer sensitivity at REPORT:84 consumes actual independent results on the field-free fixture and requires semantic/source equality before any intended predicate. The separate registry-rescan control retains the existing owner-scan budget at `crates/rdocx/src/document.rs:67143-67148`. No constant marker or synthetic increment is accepted as work sensitivity, no new numerical cap is invented, and setup/refusal/semantic failure cannot qualify as intended work RED. Actual hook/control source must instantiate these requirements before execution.

## 6. Custody, scope and remaining blockers

**0 defects.** Candidate REPORT:90-94 requires a source/config/tool/profile-bound default-feature debug libtest, canonical8MiB stack, actual Cargo artifact success, retained executable hash, exact unique member collection and positive symbol visibility. Missing/ignored/debug-disabled members are setup failure. A later controller must persist actual completed-child PID/argv/exit/raw custody before fallible postguards and bind the records to the actual child and source. No controller or future artifact/exit is invented here.

Hook/API adoption, implementation, meaningful lifecycle and real-path controls, exact source-defined cap rows, producer/record/collector review, executable membership, successful/refused activations and actual observations remain pending. The larger catalogue, tracked mapping/routing and original four-part LOCAL provider conjunction are not completed by this narrow observation contract. F297/F298/F299 gain no provider credit from it. F286's independent all-mode authority, history, calibration and physical-footprint requirements are retained. Counter-only evidence cannot establish CPU, allocation, RSS or ordinary timing improvement.

The original252/248 timing keys plus audits, historical39FAIL/214PASS, eight issue families/15 existing meters, Issue389 seven-row join, original F28579/5/407/437/445/fullF276, F29448+24, all final ordinary/CI/hash/typing/package obligations, unanswered Q06-12, repair-before-close Q05 and the14-draft barrier remain as stated at REPORT:100-102. No scope narrowing, threshold selection, API adoption or execution lease follows from this review.

Only this private review file was written. Candidate, source, canonical plans, trackers and evidence were unchanged. The independent review ends here.
