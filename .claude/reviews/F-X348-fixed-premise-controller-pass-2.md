# F-X348 fixed premise-only controller review, pass2

## Verdict

0 defects, 0 smells, 0 nitpicks. Q126 resolves pass1 D1 in the reviewed
successor. This is an independent protocol assessment, not a runtime grant or
product qualification.

P denotes
`../rdocx-s961-f-x348-codex/.claude/scratch/F-X348-implementation1/copied3-fixed-premise-controller2`.
Read the complete1008line controller, full forward diff and actual comparison
with REFERENCE-controller1.txt, HANDOVER, configuration, manifest, pass1,
the297line control script, retained first-attempt script/failure, results,
execution receipt and finalization proof. No controller or control was run.

Reviewed SHA-256 values:

- Controller: `3e7d531ad5c9b4c90c24f031038f8d546198630665d90550cff2e25af54ef25f`.
- Manifest: `48225eb1db29b772cea372adc63303e817d12f53847d660b3420f6b231360039`.
- HANDOVER: `ffa81759f423819d8ad5d9c1ab11f5511ea797ebec3dd64b351510fb488f1326`.
- Forward diff: `b9ac2bd6d1ca8324c9413e3a10e43d1ead7b4967c74df0c228ca28b719e478d6`.
- Controlled results: `b07a401d5cbbdfd38f45f4a6f88b931e826b440b621b08cff93a4b07fedc688e`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q126 closure

At `P/controller.py:728` the handler captures the stop and raises only before
finalization. Finalization begins before public raw retention at `:780`, on
the main error path at `:797` and in the final finally at `:800`. There is no
later primary after the public raw boundary. TERM during raw retention,
the raw-ledger existence boundary, final guards or final persistence therefore
does not escape those operations through the old always-raising handler.

`P/controller.py:735` retains the actual first exception object and traceback
before descriptive work. Later faults are supplemental. `:757` records a
pending stop once, preserving an earlier first error, and every retained error
clears candidate/batch success. The final observers at `:804` remain independent.
The mask is queried and verified at `:719` and `:823`, with no mask mutation
introduced and no blocked TERM passed to children.

The capturer remains installed throughout the bounded terminal-summary loop
at `P/controller.py:827`. A stop arriving after serialization changes the
captured state and earns a follow-up attempt. A failed write remains an error,
including when a later attempt returns. Three attempts cover the declared
first-write-fault then stop-during-follow-up case without unbounded retries.
Original-handler restoration is after all those attempts at `:846`, followed
by a final pending-stop check. The same first object is reraised with its saved
trace at `:854`. In-process summary/write-return context does not claim durable
filesystem evidence. No added signal authority follows this correction.

## Controlled evidence and limits

`P/run_finalization_controls.py:17` extracts the exact existing main tail as
AST nodes. Its wrapper observes locals, while MemoryPath, MemorySignal and
declared providers at `:97`, `:119` and `:179` replace workload/filesystem/signal
behavior. The script does not import or execute the controller/helper module.
The complete control flow under test includes the nested handler, first-error
retention, schedule and finalization. Its values are synthetic, not Source,
artifact, XML, process or safe-lease observations.

The ten declared cases at `P/run_finalization_controls.py:256` cover clean
completion, public raw stop, original failure plus final raw-existence stop,
Source/archive guard stops, stop after summary serialization, combined original
failure/stop/write faults, a lone write fault and the follow-up-write stop.
Assertions at `:204` check first-object and saved-trace identity, remaining
guard attempts, pending-stop evidence, persistence-before-handler-restoration
and absence of false whole-controller success. The two sensitivities at `:272`
and `:280` require the precise wrong original-disposition event and the
always-raising handler's actual first-error replacement/skipped finalization.

The retained result records ten passing unique cases and two rejected
sensitivities, bound to this controller and script by the execution receipt.
The initial attempt's failure remains explicit. Comparing the retained scripts
shows exactly one changed expectation at `P/run_finalization_controls.py:223`:
the first write failure must remain primary when the stop occurs during the
second write. This correction agrees with the required first-error policy.
It is not a controller change, twenty unique cases or an actual workload retry.
No control was rerun during this review. These observations do not establish
real OS signal delivery, helper cleanup or filesystem persistence.

## Preserved protocol

The actual source-text comparison contains only the packet-path substitution
and Q126 main-tail changes. The complete prefix through the child/profile,
Source, raw, ET and archive mechanisms, and the complete robust outer, are
unchanged from reviewed controller1. In particular:

- `P/controller.py:140` still requires Sourcewrite=false, fixed70c7c085 and the
  exact premise-only purpose, with no old-source grant. There is no Source
  mutator, old flip or restoration write.
- `:62` retains the strict5092member live full-stat Source comparison. `:115`
  and `:400` retain Source3's DIRECT19record permission-mode adaptation without
  weakening that live catalog.
- `:387` retains latest Base5's92member packet,1975archive union,615current
  witnesses and six actual prior clean leases, separately from historical
  Base4/GREEN1/Base3 custody.
- `:345`, `:584` and `:681` retain the same physical target, exact profile,
  incremental1, tool/config pins, complete reported-output archival before
  another compilation, fresh:false executable/profile/access checks and
 1309test/all4selector membership requirements.
- `:767` schedules at most five sequential inner primaries, version/check/
  conditional lib build/list/existing fourth function. The4050second child
  bounds,7200inner and8400outer bounds remain unchanged. No first3execution,
  new binary, old31anchor batch or all4GREEN batch is authorized here.
- `:214` preserves raw lines, offsets, hashes and payload bytes before decoding.
  `:255` retains actual decoded XML before ET qualification. `:270` checks the
  four actual stage buffers, qualified namespace identity, ordered labels,
  anchors/payload and saved/reopened actual owner/definition/rId joins.
  `:194` still requires actual public exit0, all21legs and all4copied-owner
  observations. Missing/partial/malformed evidence cannot be filled by controls.
- `:500` preserves Q122 stage first-error/actual-result retention, and `:859`
  preserves the robust outer's actual result/wait/lease observations and
  primary/fallback persistence. The copied4chelper remains the pinned authority
  for actual owned primary receipt, finally wait, fresh TERM20 and no KILL.

Root separately authenticates all actual Source, packet members, historical
archives and current target witnesses before any future exact-hash grant.
This review did not access the target or infer cleanup from synthetic controls.

## Handback

Only this report was written. No Source/scratch/status changes, controller or
helper imports, control reruns, scripts/tests/Cargo/policy, process probes,
artifact execution, formatting, cleanup or commits occurred. The fixed premise
runtime and Root adoption of actual raw bytes remain pending. RED/all4GREEN,
mutants, scoped gates, microscope, integration, F382 and final sprint obligations
remain pending. Review ends and ownership returns to INT.
