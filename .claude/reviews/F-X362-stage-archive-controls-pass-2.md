# F-X362, current stage and archive controls, pass 2

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Actual independent static successor review. The reviewer authored neither controller nor harness/providers/fixtures. Read HANDOVER first, actual pass1, adopted Q147, full harness delta and custody checker/sensitivity paths, all18 literal initial/final maps and aligned matrix entries, checker map, acknowledgment and retained boundaries. Only this report was written. No import, AST execution, control/script execution, Cargo, runtime, Source change, process/target probe, cleanup or commit occurred.

Packet citations below use prefix `.claude/scratch/S96.1-restart-20261116-1/F362-current-stage-archive-controls-proposal2/`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q147 closure

Pass1 D1 is resolved. Before work, `run_memory_controls.py:241` retains deep snapshots of complete initial archive/current maps and the original prior node. Every case compares its initial maps with literal expectations at `:294`, then compares complete final maps at `:309`. The common checker at `:255` separately checks exact key sets and canonical JSON full rows for both maps. Expected final maps come from the authenticated literal CASE data, not the after-state under assessment.

The prior node checks at `run_memory_controls.py:304` retain the complete original node, compare literal bytes and metadata, and compare the full SHA/size/mode/mtime/X_OK row. This closes the previous raw-bytes-only gap. All18 CASE map sets agree with their corresponding matrix map sets under direct JSON comparison.

All13 stage paths and K02 have literal unchanged final custody maps. K02 now requires no completed retained node or new archive row at `run_memory_controls.py:328`, while retaining the original complete current/archive maps. Its matrix explicitly states attempted failed copy rather than successful copy or advanced custody. The original A identity/trace, B/C order and independent attempts remain checked separately.

K00, K01, K03 and K04 have literal old-plus-new archive maps and a new reported current row, with the original unreported row unchanged. K03 additionally requires the missing sibling absent from current/archive custody and retained memory nodes at `run_memory_controls.py:333`. K04 requires the original unreported witness while the actual memory file row differs at `:336`, alongside the persisted drift list and refusal. This closes the prior adoption-after-recording counterexample.

## Three custody sensitivities

`custody_sensitivities` at `run_memory_controls.py:263` uses the same `complete_map_checks` called by normal case assessment. It evaluates the original K04 maps against literal expectations as its positive baseline. Each sensitivity copies both maps before making one actual memory change: adopt the changed live unreported row, delete the original current witness or delete the prior archive witness.

At `run_memory_controls.py:285`, rejection requires every baseline check true, maps actually changed and the selected decisive row/membership check false. K04 requires all three rejections at `:338`. Original maps are compared again at `:287`. These are genuine proposed challenges to the custody checker without editing controller source or AST. They are not executed sensitivity results or evidence that controller6 contains those mutations.

## Retained mechanism and limits

The full harness delta is limited to the custody snapshots/checker/sensitivities, aligned reached expectations, receipt fields, explicit additional grant flag and output/packet rebinding. Direct byte comparisons confirm controller6 and its eight-function AST map remain unchanged. The selected exact functions, memory filesystem/clock/supervisor/error providers, inherited Q127 writer and manifest-bound same-cache admission retain their previous scope. No real target, Source, child, artifact or new syscall provider is introduced.

The original18 cases remain13 stage and five compiler cases, with three nested K04 sensitivities counted separately. Stage A object/original traceback, all seven ordered observers and supplemental attempts remain checked. Synthetic0/101 object identity, compiler101 failure and first-error ordering through copy/preservation faults retain their prior expectations. Memory copies are still separate dictionary nodes, not host artifacts or hardlinks. Per-case outcomes persist before the final expectation assertion. No receipt proves its own persistence or an actual tool wait.

Independent hashes match manifest `4ed7a03e7612656ce1c36c8ffd8f93e9db46e8b276fe1e3925ad3d602199e090`, harness `9438da00ff67c7822491776ae56fd3f858293bb8e2e4dd7d48584fdb3b15e1d5` and HANDOVER `2da8cc11932fe16312d0401cab76db37f67d53ff55c9ece24b4aa47ad252f0d3`. Root full authentication remains separate from these bounded checks.

This clean static assessment supplies no executed control result or execution authority. All18 current cases and three nested sensitivities remain UNEXECUTED. Root authentication and a distinct exact memory-control/receipt grant remain required, followed by actual tool wait and receipt authentication. The future output directory was not accessed.

Prior34+2 component results remain attributed Root evidence, not rerun here. Actual C18/test101, real compiler outputs/profile/freshness/permissions, Source/artifact binding, actual waits, target/resource release and current installation/eligibility remain pending. Historical Source4 still needs separate plan/HLD reconciliation and runtime authority. Full F362 remains draft/unclaimed with all original borrowed-carrier, hard202/SAMEreaderArc/factory0, criteria, provider/LOCAL, implementation and final sprint gates pending. Review ends and ownership returns to INT.
