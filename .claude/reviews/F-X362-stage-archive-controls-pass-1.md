# F-X362, current stage and archive controls, pass 1

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

Actual independent static review. The reviewer authored neither the controller nor this harness, its providers or fixtures. Read HANDOVER first, full harness/providers, all18 literal cases and matrix entries, eight selected function mappings plus the inherited record writer, pins and scope boundaries. Only this report was written. No import, AST execution, script/control execution, Cargo, runtime, Source change, process/target probe, cleanup or commit occurred.

Packet citations below use prefix `.claude/scratch/S96.1-restart-20261116-1/F362-current-stage-archive-controls-proposal1/`.

## Defects

### D1, assert complete custody maps and align the copy-fault expectations

The proposed compiler controls do not establish the complete witness custody they claim. `run_memory_controls.py:263` checks only the prior archive's raw bytes. For non-copy-fault cases, `:276` through `:279` check presence of the new retained output, archive count, the reported current row and copied metadata. No check compares the complete current map to its expected membership and rows, or proves that the original unreported witness survives without being replaced by drifted facts. K04 at `:283` checks only the persisted drift-name list, while `LITERAL-EXPECTED-MATRIX.json:323` claims that the drift is not adopted as current proof.

For a concrete static sensitivity counterexample, an erroneous archiver could compute and persist the drift list, then replace the unreported current row with its changed file facts. The terminal `assert not missing and not unreported_drift` in `controller6.py.txt:341` would still produce the expected AssertionError. All existing K04 checks would still hold: the available reported copy exists, the archive count is two, the reported row is current and the exact drift name was retained. The control therefore does not distinguish refusal with preserved original custody from refusal after admitting new unreported facts. This is a harness coverage defect, not a claim that the exact current controller performs that erroneous update.

The copy-fault path has a related expectation mismatch. `run_memory_controls.py:275` explicitly skips all successful copy/union/reported-witness checks for K02. Its copy provider raises before creating the retained node at `:195`. Nevertheless K02's matrix at `LITERAL-EXPECTED-MATRIX.json:281` through `:283` lists successful output copy, old-plus-new archive union, advanced current report and exact copy metadata as literal checks. Those are not its expected reached state. Its actual intended observation is the original stage A surviving copy B and preservation-record C, with the original custody maps retained and no completed new copy. That latter custody is not asserted either.

In a separately frozen successor, retain the initial complete current/archive snapshots and compare exact expected keys and full rows after every compiler case, including failure paths. K04 must preserve the original unreported row even though the live memory file changed. Missing output must remain absent from custody. K02 must preserve its original maps and distinguish an attempted failed copy from a completed archive. Check the prior archive's full metadata/X_OK as well as bytes. Align the literal matrix with those reached expectations. A discriminating memory-only adoption/deletion sensitivity should fail on the complete-map checks without altering controller source. No control or mutant was executed in this review.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other assessed properties

The eight selected nodes are `file_row`, `safe`, `archive_guard`, `current_guard`, `stage`, `archive_outputs`, `success` and `compiler`. The extraction verifies their declared AST hashes before compiling the original nodes under explicit memory globals. The copied whole controller bytes equal the frozen controller6 reference. The separate embedded exclusive record writer retains the prior Q127 first-write/fsync/close behavior. Static node selection and byte identity are not executed control results.

The13 stage cases cover clean synthetic0/101, initial helper A, each independent post-primary fault, all seven faults and post-observer failures after returned result objects. The provider records seven ordered observation attempts. The harness checks original A object identity, retention of its original traceback node, ordered supplemental phases and returned provider-result identity. Later observation faults cannot qualify a successful stage return under the expected checks. These are coherent synthetic first-error controls, not actual helper, wait or signal evidence.

The five compiler cases exercise available-output preservation, synthetic101 rejection, stage A through copy B and record C, a missing reported sibling and unreported drift. Exact missing/drift lists, the available new copy's full metadata and distinct node identity are checked where reached. The first-error ordering checks are separate from the custody gap above. No compiler result is semantic RED or provider completion.

MemoryPath delegates path arithmetic to PurePosixPath and all selected filesystem-facing operations to dictionary nodes. The supplied os/shutil/time/supervisor/source/input providers do not expose a real target, Source tree, child or artifact. Log and lease fixtures are memory bytes. The real I/O boundary is limited to separately authorized fresh harness receipts. No real artifact scratch fallback is present.

Admission authenticates the manifest bytes, then INPUT-PINS, then the fixed controller/CASES/AST-map roster against both authorities. Execution/parsing use the same verified cache. Receipt-writer authority remains distinct from component qualification. Per-case result persistence precedes the expectation assertion, and unexpected setup failure retains a named current-case failure receipt with the original exception propagated. Root's actual tool wait and receipt authentication remain separate.

## Identities and limits

Independent hashes match manifest `ee5cd5b762a9ea677d10e5ba354c4c418494d2d39cdafbf97424b952a224b1e7`, harness `4a901a15bdc02d9a806577261268c7f9ae918549e59f3e4ae89969fd01408063` and HANDOVER `47fe74d6b78e82267514e945665241b223ce51c10cedd0024a956fa9c497c165`. Root full authentication remains separate from these bounded checks.

The prior34+2 component controls are attributed actual Root evidence. None was rerun here. All18 current controls remain UNEXECUTED. This failed static pass supplies no execution grant. Preserve proposal1, repair the harness expectations/custody checks in a distinct successor and obtain fresh independent assessment and Root authentication before a separate exact memory-control grant.

C18 real test101, actual compiler outputs/profile/freshness, Source/artifact binding, actual waits, permissions, target/resource release and current installation/eligibility remain pending. Historical39c0 Source4 is separate from current integrated source, and future source runtime still needs historical-pin reconciliation and its own grant. Full F362 remains draft/unclaimed with all original borrowed-carrier, hard202/SAMEreaderArc/factory0, criteria, provider/LOCAL, implementation and final sprint gates pending. Review ends and ownership returns to INT.
