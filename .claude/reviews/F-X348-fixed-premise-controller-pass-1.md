# F-X348 fixed premise-only controller review, pass1

## Verdict

1 defect, 0 smells, 0 nitpicks. Correct D1 in a separate frozen metadata
successor before execution. Source3 schema handling and the fixed-only/raw
qualification boundaries are otherwise coherent. No runtime or Source grant
follows this review.

P denotes
`../rdocx-s961-f-x348-codex/.claude/scratch/F-X348-implementation1/copied3-fixed-premise-controller1`.
Read all965controller lines, HANDOVER, configuration, pins, Source3 manifest
schema, exact952c derivation and raw validators. Controller SHA-256 is
`63bb89ab73074e128f5519a25fe16039e55ab89dbe2da242e898efb8a750c362`.
Manifest SHA-256 is
`2c4bcb066af2f2d45cf0fb2bfa02e141ebd22fdf9c7c55320ffd64e531f196ad`.
HANDOVER SHA-256 is
`673c876349f18f79ae870904edc1e3dc5e9baae9a5b82531ffee4d9f3a07f437`.

## Defects

### D1, Main drops finalization TERM protection before final summary persistence

**Citations**: `P/controller.py:726`, `P/controller.py:781`,
`P/controller.py:803`, `P/controller.py:807` and `P/controller.py:809`.

The fixed-only main's capturing TERM handler always raises InterruptedError,
including while main is retaining raw evidence and performing its final
observations. The predecessor explicitly deferred TERM during its finalization
at `P/REFERENCE-952c-controller.txt:634-638` and `:736-737`. Removing Source
mutation did not remove the need to retain an already captured first error
while metadata/evidence finalization completes.

The successor additionally restores original_handler at line803 BEFORE the
final SUMMARY attempt at line809. The ordinary spawned Python controller has
the default TERM disposition unless its caller installed another handler.
A single outer timeout/user TERM after that restoration can terminate it before
the final summary is written, or during that write, without setting stop_requested
or recording the captured first failure. The predecessor attempted its final
summary before handler restoration at
`P/REFERENCE-952c-controller.txt:756-759`. The new ordering therefore introduces
a concrete final persistence interval outside the capturer, despite the claimed
preserved first-error/finally protocol.

Inside the finalization interval, the always-raising handler also has unguarded
positions such as the RAW ledger existence check at line782 where an interruption
can escape finally and replace the already retained failure on the way out.
Guarded individual observers do not close either lifecycle gap. The outer's
real wait/result can still report an unsuccessful inner, so this is not a
claimed false GREEN or wrong-target signal. It loses the required inner first
cause/final evidence and stop disposition. No such actual signal was executed
or observed by this review.

**Required correction**: retain the capturing handler through final raw-evidence
observations and final SUMMARY persistence, defer captured TERM during that
finalization and then honor the pending stop without replacing an earlier
first exception object/trace. Restore the original handler/mask at the proper
final boundary without moving blocked TERM into children or adding signal
authority. Preserve fixed-only Source/read/target/archive/classifier semantics.
Retain this original proposal unchanged and obtain independent review of the
successor. Any separately authorized bounded controls should include a stop
during final raw-ledger/guard work and persistence, plus original failure and
later write failure, proving actual first-error and pending-stop retention.
This report authorizes no control execution or real children.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other protocol assessment

Source3's admitted manifest is a DIRECT19record map with hash/size/permission
mode, not a members wrapper or a full-stat catalog. `P/controller.py:400-406`
selects that schema and `:115-118` normalizes only permission-mode records.
The strict live5092source guard at `:62-76` still compares full mode and mtime
as well as bytes/hash. This adaptation does not weaken that source contract.
The manifest hash itself is frozen before member validation.

The grant at `P/controller.py:140` requires Sourcewrite=false, fixed70c7c085,
the exact fixed-premise purpose and no old_field_sha256. There is no active
Source mutator, old-variant loader, writable Source descriptor, ACTIVE_FIELD_ROW
override or restoration path. Historical old artifacts are custody inputs only.
The fixed candidate remains supported only by the prior Source assessment51b,
not by an invented compiled outcome or repair of F382.

Latest mutable-output authority is Base5's92member manifest,1975archive union,
615current witnesses and six actual clean leases at `P/controller.py:407-485`.
The prior132member Base4/six leases, Green1's721members/nine leases, Base3's1418
and previous44member controller remain separate immutable guards. Current Q125
plan adoption does not rewrite historical pins. Root authenticates actual
artifacts/processes separately. This review did not read the target.

The explicit Rust/profile/env at `P/controller.py:345` keeps opt1/debug2,
assertions/overflow, incremental1, locked/offline/jobs2 and8MiBstack, with no
new delta from actual Base5. The same-tree target and config/tool/helper pins
remain fixed. Archival at `:584` retains every actual reported filename and
executable before later compilation, including check outputs, with partial
failure custody and no mutable-target hardlinks. Fresh:false/profile/X_OK,
1309test count and all4selector memberships remain required at `:681`.

Only five sequential inner primaries are scheduled at `P/controller.py:753`:
version, check, conditional existing-lib build, list and the existing fourth
public function.30+1800+1800+120+300is4050seconds, within7200inner and8400outer
bounds with explicit remaining-time checks. No first3runtime execution,
old-product flip, new binary, all4batch or mutant is included. Final safe-lease
counts remain actual observations, not arithmetic substitutes.

Raw retention is attempted in the actual public-stage finally at
`P/controller.py:764-767`, before actual-exit and semantic qualification.
The ledger at `:214` retains every marked raw line, exact offsets/hash/payload
and original log identity before JSON decoding. Decodable actual XML buffers
are saved at `:255-260` before ET parsing. Malformed/partial rows remain
available and disqualifying, even after public assertion failure. No expected
XML is substituted. A missing public log produces an explicit missing ledger.

Independent ET qualification at `P/controller.py:270` requires exactly the
four stage buffers, namespace-qualified comments/definitions/hyperlinks,
ordered labels, actual Relationship id, correct relationship/local anchors
and child payload. Saved/reopened owner/definition/rId joins come from actual
copied-comment observations at `:300-304`. The actual public exit0,
all21leg labels/order and empty mismatch lists, no panic and all four copied
note/comment observations remain required at `:194` and `:770`. Native test
assertions still decide actual own .rels/type/mode/target/111/one-definition
and held-state predicates. Logs do not replace those assertions.

The Q122 stage first-object/trace and independent observer/write retention at
`P/controller.py:500` is retained apart from the renamed stop flag. The copied
4chelper retains actual primary receipt, owned identity/finally wait, fresh
TERM20authority and no KILL. The robust outer at `:816` keeps observed actual
result/lease/log, ordered faults and independent primary/fallback durability.
D1 concerns the changed fixed-only MAIN finalization, not a request to alter
that helper or outer. No F377 adapter or extra ps primary is introduced.

## Limits and handback

No controller/helper import, AST/parser control execution, scripts/tests,
Cargo/policy, Source/status/scratch changes, process/target probe, artifact
execution, formatter, cleanup or commit occurred. Only this report was written.
All actual fixed premises, raw buffers, safe waits, Source/artifact/current
guards and Root raw adoption remain future evidence. RED/all4GREEN/mutants,
F382 and all feature/final qualification remain explicitly pending.
Review ends and ownership returns to INT for distinct remediation.
