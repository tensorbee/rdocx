# F-X387 executable adverse-control proposal pass 1

Independent nonauthor full source/protocol review. Result: 2 defects, 0 smells, 0 nitpicks. These are control-coverage gaps. They do not overturn Source2's prior clean static source assessment or claim an observed failure in that controller. All 17 controls remain UNEXECUTED, with no actual control grant, Source application, Native runtime or product acceptance supplied.

## Custody and assessed scope

Read `/private/tmp/s961-f387-characterization-controls-proposal1/HANDOVER.md` first, SHA-256 `5dafac53e6ec0e1f53ae1e8cc1c6afb964d7d858ef4a1535598af18bf4933dbe`. Read the complete copied adverse obligations, matrix, protocol, case carrier, runner, ordinary child and unauthorized grant template, with the original Source2 controller/derive and applicable ordinary helper paths. Read the actual Source2/protocol2 pass2 report in full, SHA-256 `886e53a20f0fbf10584f0f5f192917c50fe20e8c8b23dde17119c2a2eef7ec6c`, and its Source1/Q200-Q202 context.

Independently authenticated controls manifest `12b89c2fe1e972353530f1c8f25f2282c2f41815b9c180210b753fd8b0dd1aa2`, all 16 payload members, 454,806 bytes, exact hashes, lengths and permission modes. All eight original/retained Source2 reference pairs match their declared hashes, lengths and modes. Independently authenticated the entire original frozen Source2 manifest `29057cdd96d21232e38311c8a0051a5d314764c98f443161a2551ba30acf6000`, all 61 members and 6,854,629 bytes. No original source or custody was overwritten.

| Assessed input | SHA-256 |
|---|---|
| MATRIX | `53dce4fe62848193024382546381816bd7015e24d645118531f2e8b38b835cc3` |
| case_carrier.py | `3b512cbd95b243719d0b1f039bc4629e28104dc649ac03ac8b28ce8bfe2f18bc` |
| run_controls.py | `0eee2a1b0b03043abd9d0b4c91e99f006b868b792dcd346d4aed675af730a331` |
| ordinary_child.py | `86d7907b975ec578baee10cb6a1a3305dad7fdcefd4c153a8af4c7157b2d934e` |
| Source2 controller | `68b6f5df7f5bf51b4b07a21ad8370e7079f5fc6256b0b37496ff3d3b4942045d` |
| Source2 derive | `4cf82e8fec7c2ac30b64e76085640192ca622d89ab25fce4b28b4d819fe928d5` |
| Ordinary helper | `4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a` |

Reviewed all 17 unique literal cases: C1 four, C2 one, C3 three, C4 four, C5 two, C6 one and C7 two. Each declares timeout60 and no Native/Cargo authority. The template's ordered case IDs exactly match the matrix. Scope included real grant admission, all I/O aliases, synthetic inputs, module loading/profile/trace hooks, supervisor substitution/restoration, actual child argument restrictions, exception identity and trace assertions, descriptor paths, guard/fallback/receipt/stderr faults, runner wait qualification and final custody. No candidate import, function, AST, helper, controller, child, control, compiler or process probe ran.

## Defects

### D1: Controller writer write/fsync-then-close ordering has no discriminator

The initiating C3 obligation explicitly requires that a low-level close fault after a write/fsync error cannot replace that first IO object. Citation: `/private/tmp/s961-f387-characterization-controls-proposal1/source2-reference/ADVERSE-CONTROLS.md:9`. The controller has its own concrete `record` writer, distinct from derive.write_exclusive, at `/private/tmp/s961-f387-characterization-controls-proposal1/source2-reference/controller.py:28`.

The control injection selects summary no-progress only when variant is no-progress at `/private/tmp/s961-f387-characterization-controls-proposal1/case_carrier.py:139`, fsync only when variant is fsync at :147, and a summary close fault only when variant is close at :153. Those variants are mutually exclusive. No C3 or C4 case combines a controller-record write/fsync fault with a distinct later actual close fault.

C3 always starts with the pre-child operation sentinel, and asserts that sentinel plus one later summary exception at case_carrier.py:278-284. That is useful controller-level first-cause coverage. It does not establish which IO object the low-level record writer propagates when both its body and close fail. The C7 paired faults at case_carrier.py:254-265 call only derive.write_exclusive. Their assertions cannot discriminate a regression in the separate controller.record implementation.

Consequently a controller writer that replaces its initial write/fsync exception with a later close exception could remain undetected by this proposed set. This is a missing required sensitivity case, not evidence that current Source2 record actually has that defect. The current frozen record has the expected protected first-object structure in static inspection.

Recommendation: provide finite actual controller-record write/no-progress or fsync followed by distinct post-close fault schedules. Require the actual first IO object and original traceback, the distinct later close object/trace as supplemental, actual descriptor-close disposition and failed clean admission. Where exercised through main with an earlier sentinel, keep that authentic caller primary separate and inspect the nested writer's actual first IO identity as well. Direct finite owned-file writer controls are also a possible bounded mechanism. Do not substitute the derive writer, fabricate a record outcome or infer the dual-fault result from source inspection. Freeze and independently review the revised mapping before any grant.

### D2: FD-empty qualification is skipped on the intended exception paths

`Boundaries.installed` yields inside a try/finally, restores trace/profile and the original helper boundary, then leaves ExitStack. Its `assert not self.fd_paths` is after those constructs at `/private/tmp/s961-f387-characterization-controls-proposal1/case_carrier.py:201`.

When the body raises, the generator executes its finally and ExitStack cleanup, then propagates the exception. It does not continue to that later assertion. The C7 writer exception is deliberately caught outside `with io.installed()` at case_carrier.py:256-258. The C2-C6 controller exception is likewise caught outside it at :269-271. These are the expected successful negative-test schedules, so the declared owned-FD-empty gate is bypassed on those schedules.

No common unconditional FD-empty check appears before the case result is declared satisfied at case_carrier.py:293-300. A writer implementation that preserves the expected first error while omitting close can therefore satisfy the current identity/trace assertions without the carrier detecting its nonempty owned descriptor roster. The actual outer process wait does not prove that its inner writer closed each owned descriptor before the control reported success.

Recommendation: qualify the complete actual owned FD roster unconditionally after boundary restoration and after catching the expected negative error, before any case can write a satisfied result. Alternatively protect that qualification in a finalizer that cannot be skipped during exception propagation. Preserve the actual earlier error and traceback while retaining any descriptor-qualification failure separately. An expected negative exception must not count as resource closure. Do not clear the tracking map, invent a close receipt or treat eventual process exit as the missing descriptor-close observation.

## Other assessed contracts

The real control-only grant is separate from synthetic main-shaped fixture values. The unauthorized template refuses as supplied. Runner and carrier bind the exact controls/Source2 manifests, selected Python and runtime identity before candidate imports. Source2 readiness booleans in UNTRUSTED_FIXTURES remain explicitly untrusted predicate inputs with a synthetic non-product head and empty catalog. They are not placed among real application/runtime authority or offered as Native admission. The actual new runtime and Root scheduling/grant remain future actions.

The finite I/O aliases keep the controller's constants and function objects intact while redirecting its nominal Source/Target/runtime accesses into owned case fixture directories. Actual original packet/helper reads remain genuine. Cargo config absence is clearly synthetic input, not host readiness evidence. The guard includes the path/stat/open/walk/access boundaries reached by the frozen functions, and every mapped actual path must remain under the case. No Source2 main application function, Native build, Target creation or Cargo execution belongs to the controls.

C2/C3/C5/C6 raise actual sentinel objects at a declared pre-child supervisor boundary. Actual absent log/lease errors remain missing/unsafe observations rather than successful invented waits. Genuine Source2 record, stage, guard and fallback paths do the work, and actual first exception object/original traceback-node inclusion are asserted. C5 retains fallback-file and optional stderr failures as actual supplementals. C6 requires actual receipt/source/packet fault objects and no controller process creation. D1 and D2 must still close before this coverage can qualify the full requested adverse contract.

C4 records nominal requested controller argv/cwd separately from actual ordinary-child argv/cwd. Only the exact ordinary child and genuine helper ps argument forms are allowed. It calls the unchanged original helper implementation, retains actual result/lease/wait and requires one non-observer fixture child. The ordinary child writes explicitly labeled non-Native data. Returning that actual fixture helper result through the declared boundary does not claim a real inner controller, Cargo/check/build/list/run result or Native completion. Summary persistence must still be the actual first failure and prevent clean admission.

C1's synthetic baseline and missing/duplicate/unknown/prefix mutations qualify only classifier rejection. Real physical libtest framing remains a separate later exact Native emitter gate, requiring raw output and 34 unique frames. No synthetic baseline is credited as that result, as Q200 ownership facts, a consumer two-read budget or F386/F387 support.

C7 calls only the unchanged derive.write_exclusive on a finite control-owned payload. Its declared close fault occurs after the actual RAW_CLOSE, and its first write/fsync object and traceback are asserted. No source application receipt or main runtime is created. Its applicability is limited to that concrete writer, which is why it cannot discharge D1 for the controller writer.

The runner proposes 17 actual case-carrier primaries through helper4c with timeout60, plus four nested C4 ordinary children with timeout5 and genuine finite ps observers. The 1800 campaign bound accounts for ordinary helper grace. Actual missing/unsafe waits, nonzero carrier status, assertion failures, guard drift and receipt failures stop later admission. Raw log hash, lease/result and case output custody remain distinct from the runner's outer tool-session wait, which Root must actually observe and adopt. No KILL, unknown-process signal, retry, cleanup, shared Target or automatic Native authority is introduced.

## Remaining gates and handback

Defects: 2. Smells: 0. Nitpicks: 0.

Remediate D1 and D2 in a separate phase and freeze a successor control proposal for independent review. The Source2 static 0/0/0 report remains a source assessment. Neither it nor this control proposal supplies a grant or a passed control campaign. All 17 proposed cases, real C1 emitter, application, Rust typing/build/list/run, current ownership conclusions, repaired lifecycle/Q195, provider completion, installed/native/Word/schema/resources/hash and final sprint gates remain pending.

Review operations were read-only shell/source inspection and standard-library file/hash/JSON/stat checks. No candidate import, authored function, AST, controller, helper, process probe, child, compiler, control, network, Git/status, Source, HOME, Target or cleanup operation ran. Only this report was written under the exclusive canonical report-only lease and checked by the repository prose scanner. No remediation, source adoption, grant, shared status or approval was performed. End the review pass and return the report and lease to INT.
