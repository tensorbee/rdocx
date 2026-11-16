# F-X362, canonical controller, pass 1

**Reviewed**: the complete 428-line, 24517-byte unexecuted controller at `.claude/scratch/S96.1-restart-20261116-1/F362-canonical-controller-restart1/controller.py`, SHA-256 `9cedbd29254ddf70ff819720b7318593de4551d2626bd201b5e0174d4ebfb9ef`, its HANDOVER, PROPOSAL and INPUT-PINS, pinned Source/readiness contracts, prior Source assessment and actual shared supervisor.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

This reviewer did not author the controller. The existing independent Source
assessment00458 is source-only evidence. This pass audits the proposed bounded
execution protocol and does not run it or grant execution. Only this review
file is written under Root's explicit canonical ownership grant. No Source,
other plan/review, status, policy, formatter, runtime, probe, test, Cargo,
target, compiler artifact or cleanup action occurred.

## Defects

### D1, Outer finalization can replace the first failure and lose its receipt

`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-controller-restart1/controller.py:415`
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-controller-restart1/controller.py:419`

`outer()` catches a supervisor or primary exception at411-412 and stores it in
`first` and `receipt['first_exception']`. Its `finally` then performs fallible
lease reading/JSON decoding, log hashing, helper/prose hashing and receipt
persistence without protecting those secondary operations. If any raises,
control never reaches the original `raise first` at420. The secondary
exception becomes the reported outer failure and may prevent the receipt
containing the original failure from being written.

For example, a supervisor failure accompanied by a partially persisted lease
can reach415 with malformed lease JSON. JSON decoding then replaces the
original supervisor exception and skips OUTER-RECEIPT. Likewise a hash read
failure after a real returned primary result can discard that result's outer
receipt. The tested helper's primary-launch record and finally-wait behavior
do not make these later filesystem/JSON operations infallible. No such runtime
failure was executed or claimed in this review.

Retain the original exception or actual primary result while collecting
fallible outer observations and persistence failures separately. Preserve the
first cause if later receipt writing fails, and attempt the outer receipt
without requiring successful lease decoding or every hash read first. The
inner `stage` already uses this first-versus-supplemental arrangement at
`controller.py:203-222`. Apply the same invariant at the outer boundary in a
separate remediation phase, preserving the existing4c helper and its signal
authority. A secondary observation failure must still stop qualification,
not be converted to a successful semantic run.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Bounded protocol assessment

The proposed inner workload is one check, at most one conditional existing-lib
no-run build, one exact positive selector listing and one exact runtime test.
No full test binary or prior private campaign is invoked. The new test itself
contains exactly the declared C0-disabled/C1-enabled schedules. A failed check
or build cannot authorize use of an old executable. The maximum declared
inner primaries is four, plus one ordinary interpreter outer primary.

The explicit Cargo environment pins Rust1.97.1, locked/offline/jobs2,
stack8388608, target triple, opt1/debug2/assertions/overflow and incremental0.
Ambient compiler/profile injections are rejected before the controlled
environment is installed. The input guard checks the exact tool files and
Source evidence, while the configuration guard rechecks all22 declared absent
Cargo configuration paths. The Source guard enforces the5095-file export,
358 compiler inputs and document afterimageae50e9a2. The optional build does
not change those applicability requirements.

The target is only a literal path in this proposal. Future creation requires
the separately authorized absent exclusive target and refuses existing paths.
It does not delete or reuse a prior target. Runtime output is a new sibling
directory, separate from Source and immutable proposal evidence. No F348 tree,
target, artifact or controller is reused. No standalone ps primary or F377
adapter is added.

Every reported compiler filename and nonnull executable enters the archive
union after its compiler stage, before a later compiler can overwrite it.
Reported directory file members are copied and checked for content, mode and
mtime. Prior immutable archives are guarded. Current witnessed outputs not
reported by a later stage must remain exact, and the complete current union
is rechecked at finalization. Cleanly waited failed compiler outputs can be
retained as failure evidence, without selecting an executable from them.
The actual selected existing-lib test artifact must be fresh=false with the
complete required semantic profile. Original and retained executable identity
and executable permission are checked before use, with current/archive guards
retained through the final stage.

The unchanged pinned4c supervisor writes the actual primary PID receipt before
fallible observers, attempts actual waits in finally, and requires fresh owned
identity for TERM with a20-second wait. No KILL authority is added. The stricter
controller requires the complete observed identity and safe waited lease even
for a fast-exiting child, so unavailable identity is a transport stop rather
than guessed success. Target-idle/lock/resource acceptance remains explicitly
UNADJUDICATED for Root after actual waits. D1 concerns the outer controller's
additional fallible finalization, not a reason to weaken supervisor checks.

Timeout admission reserves each next stage's declared timeout and cleanup
allowance. The proposed command timeout sum4020 and inner6000/outer6600
budgets retain their stated guard/I/O margins. The proposal does not claim
that filesystem hangs or external termination become hard-bounded Python
operations. No actual timeout, child exit, cleanup or idle result exists.

## Raw rows and semantic boundaries

The exact selector is
`document::tests::f362_current_canonical_no_tag_page_first_ingress`.
The filtered listing must contain that one test exactly once and no benchmark.
It does not invent a full-suite membership count from source test bodies.

The Source test's separately opened PAGE/cached7 premise and literal202-byte
main-part assertion precede fresh rendering documents. The first public
versioned render remains before diagnostic preparation, inventory, public
cache priming or changed-model installation. It captures Ok/Err/Panic and
held model/notes/identifier/package outcomes before later public reads. Both
raw rows are emitted before aggregate observer-purity and desired count0
assertions. These facts remain subject to actual compilation and fixture
admission, as stated in assessment00458.

The controller binds encountered row bytes to actual log line, byte offset,
JSON length/hash, complete log identity, source and executable. Missing,
partial, malformed or extra rows do not become complete collection. Primitive
tape events are checked against the pinned stage catalog. C0/C1 order, empty
versus nonempty tape, exact first Result and held-state agreement, desired
Ok(count0), actual test result and process exit remain separate observations.

Two complete rows with equal actual refusals can therefore be collected while
the desired outcome and aggregate test fail. A cleanly collected test101 is
returned through the outer wrapper as101. Compile/list/process/cleanup failure
is not semantic RED. A Panic row does not become a successful public Result.
Root still interprets the actual first cause. Neither addresses, Arc equality
nor an identical error message establishes lower ownership, installation,
eligibility or the exact leaf among13 sites. Those fields remain unknown.

## Authentication attribution and limits

Root's actual
`.claude/scratch/S96.1-restart-20261116-1/ROOT-F362-CANONICAL-CONTROLLER-AUTHENTICATION.json`
records25 checks,68592871 bytes and zero mismatches, plus its full controller
read. Root's Source authentication records5474 checks,152791619 bytes,
15 inverse edits and zero mismatches, tied to source afterimage
`ae50e9a265ce50241814b4ceefc2e74a8ef88e8bf570b33ef548cb7a78ad79f1`
and independent report
`00458bedc8284fce94f27fd19846ac08b177ef2d163dd9545d36fbbcd9007025`.
This reviewer read those authentication records and independently read the
controller and relevant contracts, test and helper code. The bulk hash checks
are attributed to Root. No new runtime or Source-authentication execution is
invented here.

D1 blocks clean controller adoption. All actual Rust types, privacy/borrows,
formatting, test membership, current fixture admission, C0/C1 observer purity,
public behavior, process waits, output archives and resource state remain
unexecuted for this proposal. A separately reviewed successor and exact Root
execution/new-target/compiler ownership grant are required after remediation.

Passing this one case would not reproduce private N01, repair the borrowed
Program/Item carrier, prove hard physical202/SAMEreaderArc/factory0, establish
current lower causality or complete A11/B4 or genuine provider LOCAL. All18
criteria, A1-A12/B1-B4, current consumer/API correspondence, mutations, scoped
review and full Source/Field/resource/installed/native/Word/hash49/CI/SemVer/
F286/RSS and sprint gates remain pending. No provider completion, reverse
dependency, claim, status, baseline, commit, push, merge, tag or publication
follows.

Review ends with this report. Ownership returns to INT. No remediation is
performed in this pass.
