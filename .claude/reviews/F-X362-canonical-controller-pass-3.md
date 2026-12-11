# F-X362 canonical controller review, pass3

## Verdict

1 defect, 0 smells, 0 nitpicks. Preserve this frozen packet and correct D1 in a
separate successor before execution. No runtime or control grant follows.

P denotes
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-controller-restart3`.
Read HANDOVER first, all658controller lines, the entire predecessor diff,
INPUT-PINS, proposal, static comparison, described controls and relevant actual
Source2 catalog/manifest schemas. Controller SHA-256 is
`ee5860fa40c04fe353aac5b6c77aa8470e7416944a0b321da0a3a2e40abb59a7`.
Manifest SHA-256 is
`856b935e6a483976f62071c2a272d25a4cba23847fdeae86b18b4a4960e1e9c0`.
HANDOVER SHA-256 is
`7ae64396b26d83191f3eae5f8b33c122a0294bd725e25f4880bc9278b63a6993`.
INPUT-PINS SHA-256 is
`aace410a7b89d4dc0522c2f40dcadc862aefc8ea8d072c44c560a6f3517a4d2a`.

## Defects

### D1, Persistence close can replace the actual first write or fsync error

**Citations**: `P/controller.py:46`, `P/controller.py:53`,
`P/controller.py:56`, `P/controller.py:57`, `P/controller.py:58`,
`P/controller.py:441`, `P/controller.py:571` and `P/controller.py:634`.

The shared record function performs os.write and os.fsync in a try, with
an unconditional os.close in finally. If write or fsync raises error A and
close then raises error B, Python propagates B instead of A. The inner retain
at line442 and outer retain at lines576/636 therefore receive B as their first
exception object. A remains only implicit exception context, rather than the
required retained first object and saved traceback, and the close fault is
not recorded as a separate supplemental event. The same helper is used by
both terminal persistence loops and the primary/completion/fallback receipts.

This is a concrete two-fault persistence path, independent of TERM. Both
controllers still fail, so this finding does not claim false semantic success,
unsafe cleanup or an observed filesystem failure. It violates the explicit
Q126 first-versus-supplemental persistence contract despite the correct
first-object retention in the callers. The helper's unchanged predecessor
lineage does not make that contract hold in this successor.

**Required correction**: preserve the actual first open/write/fsync exception
object and traceback through close, retain a later close fault independently,
and propagate the first object to the existing terminal retention machinery.
Keep exclusive/no-follow fresh paths, full-write/fsync behavior, bounded
terminal attempts and failed-durability qualifications. Add a bounded synthetic
write-or-fsync A plus close B decider for the exact persistence function, with
the corresponding clean/close-only controls. Do not run it under this review.
Obtain independent review of the frozen correction before execution.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other protocol assessment

Source2 binding at `P/controller.py:94` correctly adapts the actual tracked
catalog's permission-mode/full-stat/symlink:false schema. It still checks exact
5120file membership, rejects Source symlinks, compares actual metadata/hash and
all358compiler hashes, and binds Native06ac9c3a. Source evidence and tool/config
pins remain explicit at `:74`. No Source mutation or repair is introduced.

The selected cache-only incremental0to1 change is explicit at
`P/controller.py:132`. Opt1/debug2/assertions/overflow, Rust/tool/config,
locked/offline/jobs2 and stack8388608 remain fixed. New runtime/target literals
are separate from retired Source1. The controller requires the target absent
and creates its own directory at `:163` and `:172`. This review did not inspect
that target. Historical Source1/custody pins are not current-target witnesses.
Root still must authenticate complete custody and actual current inputs.

The four-primary maximum and exact selector remain at `P/controller.py:308`.
Check outputs are archived before conditional build. The filename/executable
union, original/retained output guards and exact fresh:false lib profile/
executable identity remain at `:226` and `:321`. No old11campaign, extra ps
primary, F377 adapter or borrowed prior executable appears. The tested4chelper
remains pinned for actual primary receipt, qualified identity, finally wait,
fresh owned TERM20 and no KILL. Actual collection, semantic outcome and target
idle adjudication remain separate.

The raw schema/purity/desired-count block at `P/controller.py:345` is unchanged.
It binds actual raw log offsets/hashes and Source/artifact identity, requires
exact C0/C1 row membership and primitive event schemas, keeps held-state/
first-result equality and off/on tape distinctions, and requires actual Ok0
for semantic success. A refusal is not accepted as success. UNKNOWN installation,
UNPROVED eligibility and UNKNOWN lower leaf among13sites are preserved.
The two new Source2 stage names are admitted through the pinned actual catalog,
without predicted event counts or invented lower evidence.

Apart from D1's shared persistence primitive, both new terminal tails implement
the intended captured-stop ordering. Inner `P/controller.py:278` and outer
`:484` defer raising while finalizing. The inner enters finalization after the
last public stage at `:343`, and on error/finally at `:411`/`:415`. The outer
does so before post-primary observers at `:529`. No later primary is launched
from either phase. Both retain first object/trace before descriptions, record
pending stop once, attempt remaining final guards/observations independently
and disqualify success after a retained fault or stop.

The exclusive fresh terminal names at `P/controller.py:440` and `:634` allow
up to three bounded attempts without overwriting a partial prior record.
Captured-state changes during persistence earn a follow-up. A later returned
write does not erase an earlier retained fault. Original-handler restoration
is after those attempts at `:446` and `:640`, followed by a final captured-stop
check and same-first-object propagation. The controller queries/verifies the
original unblocked TERM mask without changing it. Serialized payloads do not
prove their own write return or durability. All terminal records plus actual
whole-controller outcomes are required for interpretation.

## Unexecuted controls and handback

CONTROLLED-FINALIZATION-CASES describes fourteen prospective memory cases and
four sensitivities. They are explicitly UNEXECUTED. There is no actual control
script/result/receipt qualifying them in this packet. F348's ten actual
synthetic controls apply to their own exact controller and are not F362 proof.
D1's two-fault record path is not established by those descriptions.

Only this review report was written. No controller/helper/project import,
script/control execution, process or target probe, Cargo/policy, Source/status
change, formatting, cleanup or commit occurred. Source2 compilation, fixture
admission, actual raw rows/diagnostics, actual waits and output guards remain
unqualified. All18criteria, A1-A12/B1-B4, hard202/SAMEreaderArc/factory0,
borrowed carrier repair, genuine LOCAL and all scoped/final/provider/native/
installed/Word/hash/CI/SemVer/F286 debt remain pending. Review ends and ownership
returns to INT for distinct remediation.
