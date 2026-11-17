# F-X362, historical Source4 controller, pass 1

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

This is an actual independent static review. The reviewer authored none of Source4, the predecessor controllers, controller5 or its offline classifier. The CP46 report-write hold was observed until INT released it after the reported copy completion. Only this report was written. No controller, helper or project import, AST execution, script, control, compiler, formatter, test, runtime, target/process probe, policy, Source/status edit or cleanup was performed.

Packet citations below use prefix `.claude/scratch/S96.1-restart-20261116-1/F362-canonical-controller-restart5/`. Source citations use prefix `.claude/scratch/S96.1-restart-20261116-1/F362-canonical-source-restart4/`.

## Defects

### D1, enforce the mandatory staging envelope and its terminal branch state

The classifier does not enforce the complete staging protocol it declares. There are two admission gaps in the same state machine.

First, `offline_classifier.py:342` checks for a staging branch only when the current top frame already happens to be `staging.tail`. Otherwise `:345` closes `final.reopen` directly. `close_frame` at `:184` has mandatory child-completion checks for `canonical.base` at `:193`, but none for `final.reopen`. Consequently the local transition `final.reopen.before`, `final.reopen.after` is admitted without any staging entry, preparation or branch observation. The actual Source4 caller invokes `prepare_and_reopen_staged` between those two markers at `AFTER-template.rs:4241`. That function unconditionally emits staging entry at `AFTER-document.rs:31533`, preparation entry at `:31542`, preparation success at `:31552` and one selected branch at `:31563` or `:31577` before a successful caller return. A successful caller close without those observations is a missing protocol segment, not evidence that the segment succeeded.

Second, after a forced or normal staging branch is selected, `offline_classifier.py:331` merely stores `branch`. No subsequent admission guard restricts that pending return to its declared caller closure or error propagation. `open_frame` at `:154` admits shared `native.install` beneath any frame whose family is non-null, including this already selected staging tail. `advance` at `:106` immediately exempts installation from order checks. Thus an unrelated installation can open after the selected return branch, emit an installation branch and close before `final.reopen.after`, which still accepts the staging branch at `:343`. Alternatively a terminal Err while that unrelated installation is active can reach the failed-path attribution at `:244`. The extra new literals do not themselves alter the historical Source2 primitive subsequence, so the projection comparison at `:68` is not a replacement for this missing transition guard.

Both paths contradict `ADOPTED-RULES.md:33`, which requires exactly one staging branch and UNKNOWN for another continuation before caller success. They also contradict the declared missing-pair and continuation controls at `DECLARED-CONTROLS.json:84` and `:90`. The first path shows that the staging-specific checks can be bypassed entirely. The second shows that a selected consumed-self return is not treated as terminal analytical state. This can qualify a malformed transition sequence or attribute unrelated work within a staging failure cutset instead of rejecting the sequence as UNKNOWN.

Repair the offline staging state machine in a separately frozen successor. Require the observed staging envelope and completed preparation plus exactly one branch before successful `final.reopen` closure. After the branch marker, reject unrelated new work, including shared installation, while preserving the declared caller closure and actual failure-terminal rules. Qualify the repaired parser with discriminating C13, C14 and C15 cases, retaining the other declared controls. No Source4 or product change is recommended by this finding.

These are static admission findings. No synthetic control was executed, no actual malformed Source4 tape is asserted and no successful whole-input classification is claimed. In particular the fixed historical first-Err and primitive-projection checks still constrain the actual proposed run. This finding does not convert that historical Err into Ok or remove its actual failure status.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Reviewed mechanism and retained limits

Read the controller5 HANDOVER first, sole-plan acknowledgment and historical-only amendment, proposal, full754-line controller, full396-line classifier, derivation, finite protocol table, all24 declared controls, adopted rules/catalog, Source4 actual placement catalog, source contexts and clean independent Source4 pass2. Inspected the original assertions and transition logic rather than treating catalog counts or author syntax parsing as proof.

The four-child ceiling remains one check, conditional existing-lib no-run build, one positive exact listing and the unchanged C0/C1 case. The new target literal is specific to Source4. The grant requires source writes false and exact controller/classifier/packet identities. Source membership, compiler inputs, fullstat pins, tools/configuration, historical-plan reference substitution and the independently pinned current plan remain separate checks. Only the old plan path is mapped to its preserved exact historical reference.

The actual supervisor launches the primary before observation, attempts actual waits in finalization and uses TERM with grace rather than KILL. The controller retains the first actual exception object and traceback through later observations, receipt failures and finalization. The exclusive record writer retains a first write/fsync failure through a later close failure. Signal capture remains installed through persistence attempts. These static properties are not executed Q126/Q127 sensitivity results.

Reported compiler outputs are copied and guarded before another compiler child. Archives and the current output union remain distinct. Failed compiler transport permits partial-output preservation only under the actual waited lease guard, and stops dependent work. Artifact profile, fresh:false, executable identity and retained fullstat checks remain explicit. Raw row bytes, offsets, hashes and log/artifact binding are persisted before classification, including selected-child failure. Failure of persistence or qualification cannot supply semantic acceptance.

The remaining classifier logic retains the finite literal/site inventory, eight Result frames, saved failure paths, ancestor error propagation, per-caller recursive selected tails, per-item Native closure, refusal witnesses and conservative Source2 projection/first-Result/held4 comparison. Terminal Err can identify at most a reached declared cutset. It cannot establish an interior debit leaf, current reader installation or eligibility. The staging defect above prevents a clean protocol conclusion for this successor.

Independent hashes match packet manifest `7cf865361a4e6e7b763da57b37066c7ac28a7fb9f32b8a9cad0d988075419cab`, controller `d84511bbd5e11fc94782cd601828cddb89ce170fb982eb26b8e9d2346389b8d5`, classifier `24f3d8d4413f590c526dbf80caf35beaf47732612ba47d0b87c2b673437b3ebf` and current sole plan `7b58ecb6c225318481b8656b872df758fa09d30e8a8b0c2c8e77ff0ba23f4c47`. Root's full packet/source/custody authentication remains separate from these bounded identity checks.

All24 controls remain declared and UNEXECUTED. No runtime authority follows. Any repaired successor needs fresh review, authentication and a distinct exact-hash execution/target grant. Target idle and resource release require Root's separate adjudication.

The executable composition is historical39c0 Source4. F348 integrated later and is not silently included. The selector's current_canonical spelling supplies no current whole-canonical authority. Desired Ok0 remains unchanged. Source2's actual Err/101 remains failure, not semantic RED or acceptance. Full F362 remains draft and unclaimed. Borrowed Program/Item repair, hard202/SAMEreaderArc/factory0, all original A1-A12/B1-B4 and18 feature criteria, genuine LOCAL/provider, current integrated repair, scoped/mutant/HLD/microscope and installed/native/Word/hash49/CI/SemVer/F286/final sprint gates remain pending. Review ends and ownership returns to INT.
