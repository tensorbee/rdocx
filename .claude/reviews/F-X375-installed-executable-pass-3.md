# F-X375, installed executable and full70 carrier, pass 3

**Reviewed**: Frozen private full70 carrier and proposed Source3, source only.
**Verdict**: 4 defects, 0 smells, 0 nitpicks. No control execution, Source3
adoption, production phase grant or feature acceptance is supplied.

The actual nonauthor reviewer read HANDOVER first in
`/private/tmp/s961-f375-installed-full-controls1`, then SCOPE, the complete
70-row map, source derivation/preservation, actual Source2 pass2 and the
separately attributed actual53 adjudication. The approved F375 plan, shared
in-progress status and worker progress were read. The canonical branch and
freeze context are attributed to INT, not a new Git or process observation.

The packet manifest is
`43b33476b46e1fd9ac63a8f3757b4f90bbe7fa225d2e605fcdf24045c182fb0f`.
Source3 identity is
`19d6b719b6522746d4a45a85a44db08e6da56d7f589efd5dbe986aa169bf0b97`.
All 51 members and 1061880 member bytes were independently authenticated by
hash, length, full mode and nanosecond mtime, with exact physical membership
and zero mismatch. Additional checks covered all 13 selected Source2 originals
against their canonical counterparts, six unchanged modules, both forward and
both inverse textual diffs, and the ordinary helper hash. The 70 unique IDs
equal the original obligation set, with 106 authored variant calls. The bounded
authentication recorded 77 checks and 1458566 counted payload bytes, with zero
mismatches. Matching this source map does not prove the controls discriminate
their promised outcomes.

Read all eight Source3 modules and ten carrier Python files, the relevant
ordinary helper process/lease implementation, every dispatch branch and each
literal control assertion. No candidate function, import, AST, controller,
helper, control, subprocess or process probe was executed. No Cargo, product
or installed import, compiler, network, Target, held tree, cleanup, Git or
status mutation occurred. INT granted the exclusive canonical report-only
lease after its custody freeze ended. Only this report was written.

The previous D1 to D10 closure remains separately attributed to actual pass2
and its Source2 evidence. The new carrier findings below use D11 to D14.

## Defects

### D11, C17 can pass without reaching an OUT_DIR mutation

`/private/tmp/s961-f375-installed-full-controls1/edges.py:101`

The archive hook matches every role3 `.bin` file under an archives directory.
Its first match is `pyo3-config-input.bin`, archived before actual Cargo launch
at `source3/cargo_shim.py:114`. C17 logs its mutation event before attempting
the write at `edges.py:105`. However, its OUT_DIR is created only by the later
fake Cargo at `actors.py:49`.

Consequently both C17 variants attempt to write a nonexistent OUT_DIR before
that child starts. This raises an unrelated early FileNotFoundError. The
negative phase test accepts the nonzero fixture result, and C17 checks only
that capture/replay are absent and that the pre-write event exists at
`cases.py:131` and `cases.py:137`. It can therefore report PASS without an
initial directory snapshot, a successful mutation, or an OUT_DIR copy.
This is a source-derived false-positive path, not an executed control result.

Bind the injection to the reported-output archive frontier after actual Cargo
completion and directory enumeration. Retain evidence that the addition or
content change actually completed, and require the actual OUT_DIR
membership/fullstat refusal. An attempted mutation event or unrelated fixture
startup failure must not satisfy C17. Audit the shared archive-frontier hook
used by the TERM controls while correcting this predicate.

### D12, the wait marker precedes the actual wait being qualified

`/private/tmp/s961-f375-installed-full-controls1/helper_edges.py:107`

The wrapper logs wait entry and persists `helper-wait-entered.json` before
calling `actual_wait` at `helper_edges.py:111`. The watcher waits only for that
file and the Cargo-active barrier at `pipeline.py:95`. If Cargo is already
active, it can signal while marker persistence is still running or before
the real wait call begins. The admitted helper handler can raise its normal
InterruptedError there.

C25-wait accepts marker existence plus an InterruptedError at `cases.py:217`.
S13 checks notice/delegation but not that the interruption originated inside
the real child wait at `cases.py:219`. Thus a pre-call interruption can satisfy
a control promising USR1 or TERM during the actual wait. The marker's name and
the configured timeout argument do not establish that the wrapped wait ran.

Require the actual owned-Maturin wait boundary, such as the matching exception
observation from inside the `actual_wait` try block, with the expected child
and InterruptedError. Synchronize the injection to an actual stdlib wait
frontier without replacing the frozen helper. If the requested boundary was
not reached, preserve a failed or pending control rather than a PASS. Retain
the actual first exception object and saved trace where S13 promises them.

### D13, S17 does not discriminate the module admission condition

`/private/tmp/s961-f375-installed-full-controls1/pipeline.py:79`

The callable variant installs `unknown_handler`, whose code identity and
module globals both differ from the admitted nested helper. The other two
variants install SIG_DFL and SIG_IGN. There is no case with the exact admitted
code but foreign globals.

RemoteNotice checks code, then globals, then qualified name at
`source3/protocol.py:391`. The current callable fails at the first condition,
so its rejection never exercises the globals condition. Removing that
condition would still pass all three S17 variants and the positive helper
cases. The literal original S17 obligation includes a callable from the wrong
module, not only a different code object.

Add a declared negative current-handler fixture that isolates the globals
condition while retaining the actual admitted code identity and other
required properties. It must be rejected without invocation or delegation.
Also isolate any other independently promised callable-admission predicate,
while retaining a genuine positive installed-helper case. Do not replace the
production admission rule or manufacture a positive helper witness.

### D14, actor-owned children lose exceptional-path wait custody

`/private/tmp/s961-f375-installed-full-controls1/actors.py:60`

The finished-owner actor creates each ps observer and calls
`communicate(timeout=5)` without protected cleanup. Timeout or another
communication error skips its wait record at `actors.py:62`, leaving no
bounded termination/wait or stream closure for that direct child. This is
especially material after the S24 controller has intentionally exited. Later
group absence is not an actual wait of this observer.

The other actor-owned child path has the same exceptional boundary:
`read_wrapper` closes only its selector in finally, with `child.wait` after
that block at `actors.py:175`. A stream error or deadline refusal skips that
wait. `fake_maturin` owns the pending wrapper handles at `actors.py:234` but
has no protected pending-child finalizer if a read fails. The ordinary helper
owns the Maturin leader, and its cleanup cannot substitute for these direct
owner waits after that leader exits. The assertion over whatever wait files
happen to exist at `cases.py:52` also does not prove every launched wrapper
received a wait receipt.

Keep first-error and saved-trace custody while finalizing every nonexempt
actor-owned child on timeout, stream or persistence failure. Bound and record
actual waits and any unresolved child, close owned pipes, and stop dependent
work on unresolved ownership. Match wrapper launch inventory to wait custody
rather than relying on a potentially empty receipt list. Keep the explicitly
authorized S24 abandoned inner leader and S28 bounded nonchild member as
separate negative fixtures. Their deliberate historical limits do not exempt
new observer children or incidental failure paths. The protected production
`protocol.observe_identity` remains unchanged. This finding concerns the new
actor path, not a regression claim against the prior D2 repair.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Source3 changes and unchanged evidence limits

Q178's extraction exposes the real prior-Maturin archive, role qualification
and wheel/stage blocks through their ordinary production callers. It does not
fabricate a full70 admission. Q179's protected surviving-stage path was traced
through missing/changed originals, malformed wheel, unexplained survivor and
archive failures. Earlier local exceptions remain primary, failed stage copies
remain unqualified and a copy attempt is not retried or overwritten. No new
source defect was identified in those bounded changes during this pass.

The six unchanged modules and the frozen ordinary helper remain byte-identical
to their retained references. The actual18 plus35 results remain Source2
history. This review does not relabel them as Source3 runs or all70 acceptance.
The controlled Cargo/Maturin actors, inert wheels, package/save doubles and
stdlib frontiers remain expressly declared test inputs. They supply no real
Cargo, native wheel, installed Python or product acceptance.

## Known production-admission boundary

`/private/tmp/s961-f375-installed-full-controls1/source3/controller.py:331`
still requires `control_adoption.all_actual_waits_clean` to be true in later
production phases. The carrier deliberately does not generate that adoption.
Its S24 finished-owner path has no observed inner leader wait, and S28 retains
a reaped leader with false historical groupGone/leaseReleaseSafe. Separate
later group observations do not change either historical fact.

This is already an explicit pending boundary in SCOPE, rather than a new
claim that the packet fabricated success. Root must close a truthful
case-specific adoption contract before a real build. Aggregate70 PASS cannot
by itself establish clean inner waits or leases. If the Boolean refers only
to waits that actually occurred, it still does not prove an unobserved wait
occurred or that every required ownership outcome was qualified. Preserve the
negative outcomes, actual outer waits and later real quiet observations as
distinct evidence. Do not fill the Boolean by retrospectively cleaning a
historical record or silently weakening the production gate.

## Remaining gates and handback

All 106 variant invocations remain unexecuted. Remediation, a fresh independent
source pass, Root authentication and an exact control-only grant precede any
control run. Full outcome-specific adoption and actual prepare/build/install/
test phase prerequisites remain separate. Direct rustc/Python individual
PID/raw/status/waits stay UNOBSERVED under Q162. Installed3.9/3.12, the exact
three public nodes, all15 bridge cases, compiled mutants/restoration, scoped
verification, preparation/integration and all final sprint riders remain due.

No remediation occurred in this pass. Review ends and exclusive canonical
report-only ownership returns to INT when this report is delivered.
