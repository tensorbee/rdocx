# F-X375, installed executable and full70 carrier, pass 4

**Reviewed**: Frozen carrier2 and unchanged proposed production Source3, source only. Seven changed carrier Python files contain 581 added and 64 removed lines. The full sweep covers all 18 current carrier/Source3 Python files, 4930 lines, and the relevant frozen ordinary helper ownership paths.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The new finding is D15. The original D11 to D14 source defects do not survive this revision. No runtime control, Source3 adoption, phase grant, build permission or feature acceptance is supplied.

## Scope and custody

The independent nonauthor reviewer read `/private/tmp/s961-f375-installed-full-controls2/HANDOVER.md` first, then SCOPE, ROW-MAP, the prior independent pass3 report, remediation derivation, preservation records, before images, reversible diffs and actual source. The applicable repository instructions, generated review/design/risk adapters and canonical guidance were read. F-X375 remains in-progress in both shared delivery records. INT supplies the canonical branch and sole-writer custody context. No fresh Git or process observation was performed.

The packet manifest SHA-256 is `6064fd36c8099db344f6d7ae5026aba31b4199e5d4fb850c00c8c358cce88f98`. All 148 members and 2613610 member bytes independently match exact membership, SHA-256, length, full mode and nanosecond mtime, with zero mismatch.

All 52 complete predecessor members under `whole-before` match the recorded predecessor bytes, hashes, full modes and mtimes. The before and after physical rows agree, including their recorded device, inode, uid, gid and link count. These are authenticated historical records, not a fresh observation of the original packet's physical identity. No access-time stability is claimed. The first metadata-reader attempt compared the AFTER envelope directly to the BEFORE mapping and refused. Repeating the check against AFTER's actual `rows` member succeeded. No candidate operation or write occurred during that refusal.

All seven remediation forward and inverse textual diffs match their complete before/after source texts. Every production Source3 module and its identity file remain byte-identical to the preserved predecessor. Identity remains `19d6b719b6522746d4a45a85a44db08e6da56d7f589efd5dbe986aa169bf0b97`. The ordinary helper remains exact at `4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a`. Q178/Q179's prior extraction and protected stage-custody source were re-read without attributing any old execution to the new carrier.

The original 70 obligation IDs, their order, literal inputs and literal expected observations match the predecessor, with no dropped row or relabelled Source2 credit. The current map has 134 authored variant calls. C32 expands from one to 26 variants, adding 25 actor fault cases. S17 expands from three to six variants. Variants are unique within each row and retain their concrete worker dispatch. All 134 remain UNEXECUTED.

## Defects

### D15, early launch controls require a child finalizer that may never run

`/private/tmp/s961-f375-installed-full-controls2/cases.py:52`

The new complete-roster assertion unconditionally reads `actor-Maturin-roster.json` for every stream row. That file is emitted only from the Python actor's `fake_maturin` finalizer at `/private/tmp/s961-f375-installed-full-controls2/actors.py:430`. Before that finalizer is entered, the new executable must start Python, import the actor and its dependencies, load the production sources and enter `fake_maturin`. Its passive TERM disposition is installed still later, inside `_maturin_body` at `/private/tmp/s961-f375-installed-full-controls2/actors.py:321`.

C25-before-Popen injects TERM before the real helper Popen at `/private/tmp/s961-f375-installed-full-controls2/helper_edges.py:107`. The helper's existing deferral deliberately permits the actual launch, persists its PID and then raises the pending interruption at `/private/tmp/s961-f375-installed-full-controls2/helper/sprint_workflow.py:4749`. Cleanup can immediately authenticate that still-running child and send its sole known-group TERM at `/private/tmp/s961-f375-installed-full-controls2/helper/sprint_workflow.py:4784`. There is no actor startup or entry barrier before this cleanup signal. The same pre-entry race is available to the primary-launch injection used by C25-after-Popen-before-receipt and S14 at `/private/tmp/s961-f375-installed-full-controls2/helper_edges.py:91`.

A legitimate schedule therefore terminates the fresh Maturin Python process before it enters the actor finalizer. Its actual helper-owned launch, bounded wait and group closure can all be retained correctly, while no actor roster file was ever created. The unconditional read then raises FileNotFoundError and prevents the promised launch-frontier control from completing. The result depends on process startup scheduling, rather than solely on the helper behavior under test. This is a source-derived runnable-control defect, not an observed campaign failure or a claim that every schedule fails.

The strict child launch-versus-wait correspondence is necessary and must remain. Do not fix this by treating every missing roster as an empty one, catching FileNotFoundError as success, inventing a child wait, or allowing unsafe ownership to continue.

Recommendation: close the pre-entry lifetime explicitly. If these cases require actor-owned receipts, use an actual controlled startup/entry barrier that guarantees the relevant owner and finalizer are established before the cleanup race, while preserving the stated before-Popen or post-Popen injection and the frozen helper. Alternatively, define and prove a separate pre-entry outcome from actual entry/launch correspondence and the helper's authentic launch, wait and resource closure. A missing file alone cannot prove that no descendants launched. Retain complete PID-versus-wait/closed-pipe rosters for every actor that did enter and for every child it launched. Add discriminating coverage for termination before entry and for a child launched before later receipt persistence fails. Keep S24 and S28's intentional historical exceptions separate.

## Previous finding source closure

D11, actual OUT_DIR mutation frontier: the shared numeric archive hook excludes the earlier config archive, requires the completed actual Cargo wait and records whether the reported OUT_DIR source is open at `/private/tmp/s961-f375-installed-full-controls2/edges.py:65`. Mutation requires completed enumeration, writes and reads back the changed bytes, then persists completed evidence at `/private/tmp/s961-f375-installed-full-controls2/edges.py:117`. C17 requires that evidence and the particular ValueError refusal at `/private/tmp/s961-f375-installed-full-controls2/cases.py:144`. An attempted mutation or unrelated startup FileNotFoundError cannot satisfy those assertions. No original D11 source defect remains.

D12, actual wait frontier: the hook now checks the real stdlib `Popen._wait` code/globals, the exact owned Maturin object and the main thread at `/private/tmp/s961-f375-installed-full-controls2/helper_edges.py:131`. Injection occurs while that actual wait frame is active. The matching wrapper catches the actual wait exception at `/private/tmp/s961-f375-installed-full-controls2/helper_edges.py:119`. C25-wait, S13 and the genuine S17 positive require InterruptedError, matching PID, the same first object and the retained original traceback suffix at `/private/tmp/s961-f375-installed-full-controls2/cases.py:284`. The earlier pre-call marker no longer earns this credit. No original D12 source defect remains.

D13, independently isolated handler admission: wrong-code retains the original globals and qualified name, wrong-globals retains the actual admitted code and qualified name, and wrong-qualname retains the actual admitted code and globals at `/private/tmp/s961-f375-installed-full-controls2/pipeline.py:96`. Default and ignored dispositions remain separate. Every negative begins from the genuine installed helper and records zero invocation/delegation. Assertions check the isolated predicate vector at `/private/tmp/s961-f375-installed-full-controls2/cases.py:249`. The positive uses the actual installed frozen-helper callable and its real wait interruption at `/private/tmp/s961-f375-installed-full-controls2/cases.py:244`. No original D13 source defect remains.

D14, actor-owned exceptional custody: `owned_launch` registers the real handle in the owning roster before fallible logging at `/private/tmp/s961-f375-installed-full-controls2/actors.py:30`. Protected observer and wrapper paths retain their first local error/trace, close pipes and attempt bounded actual waits. `finish_owned` permits at most one individual TERM to its known, still-running direct child, with bounded cleanup waits and explicit unresolved results at `/private/tmp/s961-f375-installed-full-controls2/actors.py:42`. Maturin visits every nonfinalized roster entry even after an earlier body failure at `/private/tmp/s961-f375-installed-full-controls2/actors.py:430`.

The 25 added C32 cases use real owned Python fixture children and declared stdlib faults at `/private/tmp/s961-f375-installed-full-controls2/cases.py:535`. Their assertions bind actual PID rosters, real handle returncodes, pipe closure, exact initial timeout phase, bounded individual TERM and original first-object/trace custody at `/private/tmp/s961-f375-installed-full-controls2/cases.py:681`. Two pending children, uncertain poll state and distinct fallback-persistence faults have their own branches. Partial capture remains incomplete. Unresolved ownership refuses the campaign without rescue at `/private/tmp/s961-f375-installed-full-controls2/cases.py:725`. No original D14 exceptional-path source defect remains. D15 is a separate new pre-entry completeness requirement, not retrospective cleanup credit for an unwaited actor child.

These are source closures only. No actual fault, signal timing, child wait or passing discriminator has been observed in this pass.

## Other aspects checked

The entire dispatch and literal assertion sweep covered C01 to C24, all seven named C25 frontiers, C26 to C34 and S01 to S30, including every variant. Checks covered raw stream draining, actual wait before archive/replay, exact stdout and stderr accounting, strict parser refusals, artifact and OUT_DIR membership, atomic role tokens, argv/config refusals, immutable before images, wheel/stage restoration, saved package payload correspondence, same-wheel provenance, cache-input refusal, authenticated fault records, signal deferral and first-cause separation. No additional correctness or contract defect was identified beyond D15.

The controlled Cargo, Maturin, wrapper and new actor-fault executables remain explicit Python fixtures. The wheel/OOXML packages, distribution/import routes and read/save doubles are declared inputs. None supplies actual Cargo, native wheel, installed binding, compiler or product acceptance. The prior actual18 plus35 adjudication remains attributed to Source2 and explicitly says full70 is unqualified.

S24's finished-owner path retains the original unfinished inner lease and NOT OBSERVED inner direct wait. Its outer controller wait, real dead-owner observers and incidental wrapper custody are separate. The driver synchronously obtains known-group quiet before returning the row at `/private/tmp/s961-f375-installed-full-controls2/driver.py:61`. S28 retains its original reaped leader with groupGone false and leaseReleaseSafe false. Its deliberately unwaited bounded member is not relabelled a direct child of the observer. Separate actual quiet is required before worker return at `/private/tmp/s961-f375-installed-full-controls2/pipeline.py:174`. Neither later census cleans a historical lease. Sequential driver control keeps these boundaries before dependent rows.

No production admission shortcut was added. Source3's existing `all_actual_waits_clean` condition remains unchanged at `/private/tmp/s961-f375-installed-full-controls2/source3/controller.py:331`. Its truthful outcome-specific replacement remains a separate Root decision and review. This packet does not fill the condition, generate an adoption record or grant a real build. Future admission pins/counts must refer to the actual current carrier, not the historical 106-variant draft.

No additional structural, panic/error-boundary, package/XML or test-evidence finding was identified in this bounded source sweep. This is not installed or native qualification of those behaviors.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Remaining gates and handback

Remediate D15 in a distinct author phase, preserve this packet, then obtain a fresh independent source pass. Root whole-packet/tool authentication and an exact control-only execution grant precede any actual campaign. All 70 rows and 134 current variant calls remain unexecuted and unadopted. Source3 applicability, truthful outcome admission, changed-admission controls, dynamic phase prerequisites, actual installed3.9/3.12 nodes and all15 bridge cases, compiled mutants/restoration, scoped verification, integration and sprint final gates remain due. Q162 individual real production direct-probe PID/raw/status/waits remain UNOBSERVED.

No candidate function, candidate import, AST, schema validator, controller, helper, control, process probe, subprocess, Cargo, compiler, uv, install, product import, network or cleanup operation was executed. No Source, Git/status, HOME or Target state changed. Only this report was written under INT's exclusive canonical report-only lease. Review ends and ownership returns to INT.
