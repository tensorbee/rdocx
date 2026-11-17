# F-X375, installed executable and full70 carrier, pass 5

**Reviewed**: Frozen Carrier3, all new lifetime logic, complete 70-row/138-variant dispatch and whole-source correspondence to the prior independent review. Ten changed copied members have 320 added and 79 removed lines. Six are Python carrier files. The current 18 carrier/Source3 Python files total 5098 lines.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. D15 survives in shared early-persistence consumers. D16 is a new instrumentation ownership/error-priority finding. No actual controls, source adoption, build permission or feature completion is supplied.

## Scope and authentication

The independent nonauthor reviewer read `/private/tmp/s961-f375-installed-full-controls3/HANDOVER.md` first, then the current SCOPE section, actual pass4 report, Carrier3 derivation, reversible diffs, complete before images, preservation records and current source. Prior review knowledge was reused only after checking exact source correspondence. The canonical branch/status and exclusive report lease are supplied by INT, not a new Git observation.

The handover SHA-256 is `ee78ad28ab42092699cb8cce0bf1c97390dc6d449a6c4d97bb5d285cd6038dbf`. The manifest is `afde54e9a37c80926859889c17cc253d4454138853fbe67b2709dbbe6ab3384b`. All 323 payload members and 5477101 bytes authenticate against exact membership, hash, length, full mode and nanosecond mtime, with zero mismatch.

All 149 complete Carrier2 predecessor members, including its manifest, match the preserved before images and metadata. The recorded original physical before/after rows agree. This authenticates retained documentary correspondence, without claiming a fresh original-process or access-time observation. All ten complete textual forward/inverse diffs match their actual before/after texts. No patch or inverse was executed.

Every production Source3 module, its identity and the ordinary helper remain byte-identical to the previously reviewed Carrier2 before images and retain their exact metadata. The unchanged driver, edges, fixtures and support also match their pass4 source. Principal assessed pins are:

| Input | SHA-256 |
|---|---|
| Current ROW-MAP | `6afaefb0875a2bbebb28009197ccd73440e722329f56a7609cb5b85adb45eb92` |
| Source3 identity | `19d6b719b6522746d4a45a85a44db08e6da56d7f589efd5dbe986aa169bf0b97` |
| Production controller | `dfb9200e608c7d2606295d1f5fbdaaed6a1d03f81cc31fa1e070cd8126844fd7` |
| Production protocol | `80378afd16b198fa187cb5cb939112a3149a529e77c83c2b21b270c26608ab61` |
| Ordinary helper | `4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a` |
| Actor entry | `3f6f40fefc3965a8725abf2fa9e354b96852f9e5ed03a678dd13c5af9b7eef73` |
| Actors | `e986a3b9452fe3993351535118f3d357bccb150827f1c6034327038920ab3f8f` |
| Cases | `b769fb9fe79edc26b0cc4ef222f2e5f224a00e21da4a640d9c01d113f0f7faea` |
| Helper edges | `ae79efb319d5481be0844282183fcdf2d21c1813245f5ae4b906de021f2f8bca` |

All 70 original IDs, row order, literal inputs and literal expectations remain. All original 134 variants remain in order, with four added C32 variants for 138 total. Every effective callable resolves to the actual worker dispatch and a current source definition. The added variants are three `entry_lifetime_case` calls and one `actor_custody_case` call. All 138 are UNEXECUTED and unadopted.

This review performed read-only shell/source inspection and stdlib file/hash/JSON/text-diff checks. No candidate import, function, AST, controller, schema validator or control was executed. INT separately discloses that the author also used read-only shell cat/rg/ls/Git inspection alongside stdlib authoring and AST parsing. This report does not inherit the packet's blanket description that only stdlib operations occurred. Neither source parsing nor documentary authentication proves a runtime outcome.

## Defects

### D15, the startup guard still omits S15's early cleanup frontiers

`/private/tmp/s961-f375-installed-full-controls3/helper_edges.py:164`

The new protected actor entry is appropriate for the three named cases in this whitelist. The actor installs passive TERM and enters its protected finalizer before atomically publishing its PID-bound entry at `/private/tmp/s961-f375-installed-full-controls3/actors.py:428`. The carrier waits for that entry at the helper-owned TERM boundary, preserving the original before-Popen and primary-launch injections.

The same early-cleanup invariant also applies to S15. Its `persist-primary-launch` variant uses the same primary-launch write frontier at `/private/tmp/s961-f375-installed-full-controls3/helper_edges.py:93`. The immutable helper is still deferring TERM during that write, so it launches, persists and immediately raises the pending interruption at `/private/tmp/s961-f375-installed-full-controls3/helper/sprint_workflow.py:4751`. S15 is absent from the guard, so its cleanup may TERM the new Python actor before protected entry or roster persistence.

S15 `persist-observed` is another affected actual consumer. Its USR1 arrives while the helper persists its kernel identity observation. Deferral is already false, so delegation can interrupt immediately. A successful kernel identity observation does not prove that the child has entered Python's actor finalizer. The helper's observed-phase write is at `/private/tmp/s961-f375-installed-full-controls3/helper/sprint_workflow.py:4757`. This variant also bypasses the entry guard.

Both variants still reach unconditional actor roster and entry reads at `/private/tmp/s961-f375-installed-full-controls3/cases.py:53`. A valid early interruption and actual helper cleanup can therefore leave no actor-generated file and fail the control on unrelated FileNotFoundError. The same D15 invariant survives on these shared consumers. This is a source-derived schedule, not a claim that every execution fails.

The early-caller sweep distinguishes the following paths:

- C25-before-Popen, C25-after-Popen-before-receipt and S14 now have the protected-entry guard.
- S15 persist-primary-launch and persist-observed can enter cleanup before actor entry and remain unguarded.
- S15 persist-not-started occurs before helper handler installation and remains pending only, as its assertion states at `/private/tmp/s961-f375-installed-full-controls3/cases.py:249`. Finished persistence, lease/output close and handler restoration occur after owned cleanup. They do not prove a missing early-entry guard.
- S16 before-install and after-restore are pending-only routes. S13, S17's real wait/handler probes, S26 and S27 use actual Cargo-active or wrapper execution evidence before the interruption. Remote wrapper faults and C25 drain/archive/replay/terminal frontiers likewise occur after actor entry. These do not justify excluding the two S15 early variants.

Recommendation: enforce the protected-entry requirement through a shared carrier invariant for the actual known Maturin owner/group before helper-owned TERM, rather than a named-row whitelist. Preserve the actual injection locations, the immutable helper and its real signal/wait accounting. Keep bounded startup failures explicit and reject stream credit after cleanup. The separately proved C32 pre-import branch must remain distinct. Never treat a missing roster as empty, invent a direct wait or waive launched-child correspondence. Add actual future discriminators for both S15 early variants and a guard that rejects an unproved startup lifetime.

### D16, fallible instrumentation can hide a launched child and replace real outcomes

`/private/tmp/s961-f375-installed-full-controls3/helper_edges.py:110`

`HelperEdges.popen` creates a real child and appends it to `self.children`, then persists `actual-helper-Popen-return` before returning the handle. If that log raises OSError, the frozen helper's `child = subprocess.Popen(...)` assignment at `/private/tmp/s961-f375-installed-full-controls3/helper/sprint_workflow.py:4749` never completes. Its protected child variable remains None. Although the edge object still holds the actual handle, the integration finally only restores patches and consumes startup-barrier errors at `/private/tmp/s961-f375-installed-full-controls3/pipeline.py:164`. It does not finalize the edge's launched-child list. The actual newly launched Maturin or helper-observer child can therefore lose its direct owner's bounded wait custody.

`WrapperEdges.popen` has the same handoff hole for actual fixture Cargo and ps observers at `/private/tmp/s961-f375-installed-full-controls3/edges.py:194`. It logs before returning the real handle. A log failure leaves the production shim's child variable unassigned at `/private/tmp/s961-f375-installed-full-controls3/source3/cargo_shim.py:231`, or the protocol observer's child variable unassigned at `/private/tmp/s961-f375-installed-full-controls3/source3/protocol.py:417`. Their finally paths cannot wait a handle they never received. A later group disappearance cannot supply that missing direct wait. These are concrete fallible persistence paths in `support.log`, including actual writes and fsync, not hypothetical replacement PIDs.

The same instrumentation ordering affects first-error and syscall-result custody. After an actual wait raises, logging the error can itself raise and replace the original object/trace before the bare re-raise at `/private/tmp/s961-f375-installed-full-controls3/helper_edges.py:120` and `/private/tmp/s961-f375-installed-full-controls3/edges.py:201`. Logging a returned wait can prevent its actual result from reaching its owner. After an actual group TERM succeeds, the post-signal log can raise before the hook returns at `/private/tmp/s961-f375-installed-full-controls3/helper_edges.py:190`. The frozen helper then does not append its actual TERM or select its required 20-second signaled wait. Likewise, logging after actual handler installation at `/private/tmp/s961-f375-installed-full-controls3/helper_edges.py:201` can raise before the helper records that installation and becomes responsible for restoring it.

The existing actor launch-persistence controls exercise `actors.owned_launch`, which registers ownership before its own logs. They do not exercise these two separate Popen adapters or their downstream observation failures. D16 is therefore a distinct uncovered publisher of lost ownership and altered first-error/result semantics, rather than a claim that the repaired actor finalizer is absent.

Recommendation: retain real child ownership through a protected handoff before any fallible instrumentation. If handoff cannot complete, its actual known handle still needs bounded owned cleanup and honest wait/pipe evidence. Prefer preserving the actual operation's return/raise behavior and retaining observer persistence failures for refusal after owned cleanup. Keep an existing syscall exception and saved trace first, with later logging failures supplemental. When the logging error is the first actual local failure, preserve it without losing the launched child. Protect actual returned wait, successful TERM and handler-install/restore outcomes from post-operation observer failures. Apply the same result/ownership discipline across shared instrumentation consumers and add focused future persistence-fault discriminators for both adapters and their wait/signal edges. Do not fabricate cleanup receipts, add KILL, signal unknown processes or introduce a second group-rescue owner.

## Remediation and coverage assessment

D11 remains closed in the source: numeric reported-output archives follow the actual Cargo wait, C17 requires completed OUT_DIR enumeration and mutation/readback, and its assertion requires the specific semantic refusal. The archive TERM frontier still excludes early config capture. D12 remains closed for the intended actual wait interruption: the hook matches real stdlib wait code, the owned Maturin object and actual exception/trace. D16 is a separate newly identified failure of its logging instrumentation, not a pre-call marker being accepted again.

D13 retains independently isolated code/globals/qualified-name negatives, default/ignored states and the genuine installed-helper positive. D14's actor-owned ps, wrapper and pending-child finalizers remain protected, with first-error/trace and actual PID/closed-pipe rosters. Their original actor-path defects do not survive. D16 records the analogous gap in different instrumentation owners.

The four new lifetime variants were traced through actual process launch, source branch, wait/status and error assertions:

- `entry-preentry-TERM` binds the launched PID/PPID to a closed pre-actors-import branch at `/private/tmp/s961-f375-installed-full-controls3/actor_entry.py:19`. That branch has no child-launch path or fallthrough. The parent requires its actual initial TimeoutExpired, exactly one individual TERM, actual signal exit and closed pipes at `/private/tmp/s961-f375-installed-full-controls3/cases.py:792`. It explicitly leaves capture incomplete. Missing actor files alone are not its proof.
- `entry-startup-failure` uses the same reached source branch and captures actual exit94. It is separate from an entered actor's finalizer.
- `entry-receipt-persistence` raises the declared local OSError inside the real actor's protected entry receipt at `/private/tmp/s961-f375-installed-full-controls3/actor_entry.py:33`. Its assertions require the actual child exit, parent capture/wait, exact zero-launch finalizer roster and original child error identity/trace. It does not fabricate an empty roster for a process that never entered.
- `Maturin-child-before-receipt-persistence` retains a real child registered before the later Maturin launch log fails and checks its exact PID against finalizer custody at `/private/tmp/s961-f375-installed-full-controls3/cases.py:685`. It supplements the existing actor fault controls. It does not cover D16's separate adapters.

The full row sweep retains C01 to C24, all seven C25 frontiers, C26 to C34 and S01 to S30. It retains original byte/parser/archive/current-row/role/config/stage/package/provenance/cache/fault-record and signal-deferral assertions. All 138 effective dispatch slots map to real carrier functions. Syntax and mapped names are not runtime discrimination or a passing campaign. The prior Source2 actual18 plus35 records remain separately attributed and unmodified.

S24 and S28 retain their deliberately unsafe or unobserved historical inner lifetimes. Their incidental observer/wrapper resources remain separately required. The unchanged driver and pipeline still require actual later known-group quiet before dependent rows, without rewriting old flags or inventing an inner direct wait. No new historical exception or admission shortcut was introduced.

## Source applicability and remaining authority

Whole-byte correspondence preserves all eight production Source3 modules and the exact ordinary helper reviewed previously. That supports source applicability only. It does not turn prior Source2 execution into Source3 or current-carrier controls. Carrier changes, including D15/D16 remediation, still require their actual affected controls under a separate exact Root grant after clean independent review.

The production controller's unchanged full70 adoption condition remains pending. Outcome-specific admission must be refreshed to the final repaired carrier and its exact row map, effective sources and chronology. Code4 remains a separate future reviewed admission-only change with its own actual controls and whole-source applicability proof. No Source3/adoption/build permission follows this review.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Execution and handback

No candidate import, function, AST, schema validator, controller, helper, control, process probe, Cargo, uv, install, product import, network or cleanup operation was executed. No Source, Git/status, HOME or Target state changed. Only this report was written under INT's exclusive canonical report-only lease. Remediation begins only after this completed review returns to INT. All 138 current controls, actual adoption, installed3.9/3.12 nodes, all15 bridge cases, mutants/restoration, scoped verification, integration and sprint final gates remain pending. Q162 individual real production direct-probe evidence remains UNOBSERVED.
