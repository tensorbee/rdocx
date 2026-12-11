# F-X362, canonical controller, pass 2

**Reviewed**: complete successor controller `F362-canonical-controller-restart2/controller.py`, 542 lines and30475 bytes, SHA-256 `f7cfbf5c071afa48c127d8e65efbec3c7a5dc062a488e10b25bce43d7bdc8f1a`, its exact predecessor diff, HANDOVER, LINEAGE, PROPOSAL, pins and declared controlled cases.
**Verdict**: 0 defects, 0 smells, 0 nitpicks in this bounded static protocol assessment. Pass1 D1 is closed by the inspected successor.

The actual reviewer did not author either controller. Only this report is
written under Root's explicit canonical grant. No controller/authoring script
was imported or executed, and no controlled case, subprocess, probe, Source
edit, compiler, formatter, policy command, target access, status transition or
cleanup occurred. This is not a runtime result or execution grant.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## D1 closure

The successor's `retain` at
`.claude/scratch/S96.1-restart-20261116-1/F362-canonical-controller-restart2/controller.py:412`
keeps the original exception object as `first`, records its phase and appends
later exceptions as ordered supplemental errors. The actual returned supervisor
result object is retained separately at439. It is not overwritten with a
fabricated result after a later observer or persistence failure.

Controller hashing, request persistence, helper import, environment persistence
and supervision are within the first-cause capture. The subsequent lease read,
JSON decode, lease/log/helper/prose hashes and primary-lease qualification each
have an independent exception boundary. A failed lease decode cannot skip the
remaining observations or the primary receipt attempt. See the successor at
`controller.py:422` and `:448`.

The primary receipt is attempted at480 regardless of observation failures. Its
payload describes raw primary facts and UNQUALIFIED or FAILED outer status,
not a clean/safe outer outcome before its own write returns. The separate
completion record describes the preceding primary-write return and observed
digest, explicitly without granting semantic or cleanup acceptance. A failed
primary write, primary-receipt hash or completion write triggers the independent
exclusive fallback at514. It does not overwrite a partial primary or retry
under arbitrary names. Failed fallback persistence and best-effort stderr
failure remain supplemental. See `controller.py:475`, `:487`, `:509` and `:530`.

If persistence fails, durability remains failed or unknown. The retained first
object is rethrown at533, rather than reconstructed from text or replaced by a
later JSON/filesystem error. If there was no earlier error, the first actual
later failure becomes first while the raw primary result remains available as
data. With all required observations/writes returned, the actual primary exit
is returned unchanged, including101. These changes address the original D1
failure path without weakening its process or semantic qualification.

## Independent static comparisons

The reviewer independently compared the byte region containing all ten complete
non-outer functions against restart1. It is identical, including nested helpers
inside `main`: `sha`, `record`, `file_row`, `config_guard`, `inputs_guard`,
`source_guard`, `environment`, `load_supervisor`, `safe` and `main`.
The header comparison shows only the required PACKET literal change from
restart1 to restart2. The final dispatch remains unchanged.

The selected successor INPUT-PINS is byte-identical to restart1. Independently
compared all six PREDECESSOR members against their original files, with six
successful byte comparisons. LINEAGE's mode/mtime custody claims are recorded
as such, not promoted to a new bulk metadata authentication by this reviewer.

Direct read-only hashing confirms:

- Controller `f7cfbf5c071afa48c127d8e65efbec3c7a5dc062a488e10b25bce43d7bdc8f1a`.
- Packet manifest `6fbc8cfb2ab18b3c3e35371a85710a1b82839fe7ad494f180869dc7fa5dc8271`.
- Exact diff `00848c3fc000bbfbb2994b550699ab8c763b47c75a66c869c4486f9d496ef6e6`.

The predecessor9ced and its failed pass1 assessment remain historical evidence.
This successor does not rewrite their outcome or claim they were executed.

## Unchanged bounded protocol

The byte-exact inner protocol retains one check, conditional one existing-lib
no-run build, one exact positive selector listing and one exact C0/C1 test.
Tool/config/Source guards, explicit opt1/debug2/assertions/overflow/incremental0,
fresh=false artifact qualification, complete Cargo filename/executable archive
union before overwrite and final current-output/archive guards remain as
assessed in pass1. No new target reuse, retry, broader test campaign, Source
change or provider claim is introduced.

The unchanged4c supervisor retains actual primary-launch receipt before
observers, actual finally waits, full identity qualification, fresh owned
TERM with20-second wait and no KILL. The new outer evidence records do not
claim a wait or lease was safe merely because a requested PID or synthetic
receipt exists. Raw primary cleanup flags remain primary facts, distinct from
outer persistence/qualification. No standalone ps primary, F377 adapter or
new signal authority is added. Target idle/lock/resource acceptance remains
UNADJUDICATED for Root after actual waits.

Raw rows still bind actual log bytes, source and executable. Collection
completeness, C0/C1 first-result and held-state agreement, observer purity,
desired Ok(count0), actual test result and transport exit remain separate.
Complete equal refusal rows do not become successful semantics. A cleanly
collected101 remains101. Compile/list/process/cleanup failures are not semantic
RED. Addresses, Arc equality and matching error strings do not establish
lower installation, eligibility or the leaf among13 sites.

## Controlled cases and remaining evidence

`CONTROLLED-OUTER-CASES.json` declares O0-O9 for original0/101 results, original
supervisor errors, malformed/missing leases, independent observer/hash errors,
primary/completion/fallback persistence failures and pre-supervision setup
failures. Its proposed assertions distinguish original object identity,
ordered attempts, supplemental errors, unchanged primary result and absence
of false durability/clean flags. The declarations and sensitivity descriptions
are consistent with the inspected amendment, but NONE was executed. Fake
provider outcomes cannot be reported as real process waits or runtime evidence.

Root's prior Source5474-check authentication and prior controller25-check
authentication remain attributed to Root, with Source afterimage
`ae50e9a265ce50241814b4ceefc2e74a8ef88e8bf570b33ef548cb7a78ad79f1`
and independent Source assessment00458. They do not authenticate an executed
successor runtime or qualify uncompiled Rust. Root still needs full successor
packet adoption/authentication and separate grants for any controlled-case
exercise and real controller/new-target/compiler execution, without policy
or F348 overlap. Reusing unused prospective runtime/target literals is not
evidence that those paths exist or are idle. This reviewer did not inspect them.

The borrowed Program/Item repair, actual current-lower causal ownership,
hard physical202/SAMEreaderArc/factory0, all18 criteria, A1-A12/B1-B4,
genuine provider LOCAL, current consumer/API correspondence, mutations,
scoped independent review and full Source/Field/resource/installed/native/
Word/hash49/CI/SemVer/F286/RSS/sprint gates remain pending. No claim, provider
completion, reverse dependency, status, baseline, commit, push, merge, tag or
publication follows this clean static assessment.

Review ends with this report. Canonical ownership returns to INT. No
remediation or execution occurs in this pass.
