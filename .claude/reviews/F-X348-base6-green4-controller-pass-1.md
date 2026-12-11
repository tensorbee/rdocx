# F-X348 Base6/Green4 controller review, pass1

## Verdict

1 defect, 0 smells, 0 nitpicks. Correct D1 in a separate frozen successor
before execution. No Source/runtime grant follows this review.

P denotes
`../rdocx-s961-f-x348-codex/.claude/scratch/F-X348-implementation1/base6-green4-controller-proposal1`.
Read HANDOVER first, all1168controller lines, the full predecessor diff,
latest Root runtime authentication/roster addendum, derivation proof, relevant
pins and descriptor control script/results/receipt. Controller SHA-256 is
`3a1e34c2eb64dd52babeaf0300c8bcb40fc86f80d7536b4c08faff09ca444be3`.
Manifest SHA-256 is
`e7acedf9f6cf5cc13c7fa5a7266cb11a03ba1537e3e217e25174eca0c9eabb3e`.
HANDOVER SHA-256 is
`58f107dff73430d2f36d06c1c5439556e5e07eb97ddda894b7c3f118979400fd`.

## Defects

### D1, Failed open grants an owned-incomplete restoration exemption

**Citations**: `P/controller.py:810`, `P/controller.py:811`,
`P/controller.py:812`, `P/controller.py:813`, `P/controller.py:903`,
`P/controller.py:904`, `P/controller.py:952`,
`P/run_source_descriptor_controls.py:142`,
`P/run_source_descriptor_controls.py:149` and
`P/run_source_descriptor_controls.py:157`.

replace_field sets owns_mutation and owned_incomplete_write before attempting
os.open with O_TRUNC. If open raises, neither an opened descriptor nor an owned
truncation/write exists, but both flags remain true. The old-phase finally
therefore calls replace_field again as an allegedly owned restoration.
That call's line810 bypasses the exact fixed/old hash restriction for ANY
same-mode non-symlink content when expected is fixed and the stale incomplete
flag is true. The terminal retry has the same authority path at line952.

For example, an initial open failure followed by foreign same-mode content
before the finally restoration causes the foreign hash to be accepted and
truncated rather than refused. Even without that drift, a failure before any
mutation unnecessarily grants a restorative write. This contradicts the
stated restriction that only this controller's actual incomplete mutation may
receive the exceptional restoration authority. Exclusive writer intent does
not make the explicit foreign-drift guard correct.

The actual open-only synthetic case does not reject this state. Its shared
assertions require owns=true and incomplete=true even when its only event is
the failed open. Thus the six descriptor passes support their first-error
claim but do not qualify the Source mutation ownership transition. No actual
foreign overwrite or failed Source open was observed by this review.

**Required correction**: acquire mutation/incomplete ownership only after the
truncating open has actually returned, preserving any preexisting valid owned
state if a later restoration open fails. Do not create or broaden restoration
authority from a failed initial open. Keep legitimate partial-write recovery,
original first error/trace, deferred stop and full fixed restoration. Add
bounded deciders for failed initial open with unchanged Source, failed initial
open followed by foreign hash before finally, and genuine owned partial write
followed by restoration. The foreign case must refuse without a second
truncating open. Preserve the original packet and obtain independent review
of the exact successor. This report authorizes no control execution.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other protocol assessment

The latest authority at `P/controller.py:436` and `:469` is correctly the
actual fixed-premise seal5e7d,91members,1977archive union,615current witnesses
and six actual clean leases. The actual Root session19377exit0 qualifies
fixed premises only. Historical Base5/Base4/GREEN1/BASE3 and copied-source
packets remain immutable inputs, rather than substitutes for current outputs.
Root's roster addendum is pinned. No unrelated historical workload rerun is
needed merely to prepare this proposal.

`P/controller.py:185` retains exactly21 distinct acceptance leg labels in
order, original20 plus rich-fragment-copied-note-comment. The four copied
saved/reopened note/comment observations at `:213` are additional observations,
not four extra legs or a17line acceptance inventory. Old classification at
`:218` requires the exact four copied anchor mismatch strings and the original
per-leg27counts/normalized labels. At `:231` it requires one intended aggregate
panic, actual failed test summary and exactly31total anchor-only mismatches.
run_public additionally requires actual101 and qualified transport at `:870`.
Non-anchor/setup/missing/malformed observations cannot become RED.

Old and fixed raw ledgers and buffers have distinct phase labels at
`P/controller.py:241`, and available rows are retained in run_public finally
before qualification at `:862`. JSON offsets, raw bytes and hashes precede
decoding, and actual decoded XML is saved before namespace-aware ET checking.
`P/controller.py:297` retains donor Mark anchors, qualified rId/definition/owner,
ordered labels/payload, and actual saved/reopened owner/definition/rId joins.
Only the old output relationship anchor predicate differs, requiring the
actual erroneous MailMerge1 while Rust still expects Mark. Fixed still
requires Mark. No test assertion is weakened or expected XML substituted.

The exact afterimages are fixed70c7 and oldd7 at `P/controller.py:102`.
The old afterimage's only product inverses and unchanged tests are admitted
Source3 evidence, not edits performed by this review. Grant validation at
`:147` requires explicit Sourcewrite=true, both hashes and the exact two-phase
purpose. ACTIVE_FIELD_ROW at `:63` accounts only for the selected physical
field variant and its natural post-write metadata, leaving other5091records
strict. The transition records an effective full catalog and never utimes.

Apart from D1's ownership boundary, the schedule explicitly attempts fixed
restoration in the old-phase finally at `P/controller.py:899`, and retains
failure/stop before dependent work. Fixed work requires five actual clean old
leases, restored Source, old qualification and source/archive/current/pin guards
at `:912`. The terminal restoration at `:947` avoids rewriting an already
successful fixed Source, preserving the fixed artifact's natural mtime
applicability. Foreign-hash refusal must retain this intention after D1 repair.

The fixed sequence at `P/controller.py:924` executes all four exact selectors,
each requiring actual exit0/no panic. Its fourth function also requires full
21leg/four-owner/raw qualification. Whole-batch success requires four outcomes,
restored Source and actual twelve inner clean leases. Old qualification and
all4passing candidates remain subject to Root adoption, with RED/final feature
acceptance flags false.

Stage, compiler/build/check/run_case and full output archival retain the
reviewed predecessor logic at `P/controller.py:534` through `:751`. Every
actual reported filename/executable is archived before later compilation,
including safe partial compiler failure output. Immutable dedup does not
hardlink mutable target files. Unreported current outputs remain guarded.
Fresh:false, exact semantic profile,1309test inventory/all4membership and
retained/original executable access/hash/source bindings remain mandatory.

The same physical worker/exclusive target, Rust1.97.1, incremental1 cache,
opt1/debug2/assertions/overflow, locked/offline/jobs2 and8MiBstack are unchanged.
The full schedule is at most twelve sequential inner primaries,8970seconds
of child bounds within14400inner and15600outer. No new binary, flag, extra ps
primary or F377 adapter is added. The copied4chelper retains actual primary
receipt, owned identity/finally wait and fresh owned TERM20/no KILL authority.

Q126 captures TERM through Source restoration/final raw and guard work at
`P/controller.py:766`. Pending stop is retained once and prevents dependent
children. The final summary loop and handler-restoration ordering at `:987`
retain the reviewed predecessor behavior. Stage and robust outer at `:1019`
retain first-object/trace and actual result/lease observations separately from
persistence/cleanup claims. They do not reconstruct success from guessed PIDs
or receipt arithmetic.

## Controlled evidence and limits

The exact-AST descriptor controls actually passed six memory cases, with two
old write/fsync-plus-close sensitivities rejected for the wrong first object.
The script/receipt/results are bound to this exact controller. The current
descriptor code retains write/fsync A and its trace through close B, separately
records A then B, and propagates A. A close-only failure remains primary and a
failed open does not invent a close. No failed control attempt is claimed.
D1 concerns the separate ownership flags, not those demonstrated Q127 results.

The combined two-phase main is UNEXECUTED. Its combined control plan is
documented only. Prior Q126 controls and actual fixed-premise qualification
are their own scoped evidence, not composed Source/TERM/restoration proof.
Any successor controls need their own specific grant and retained outcomes.
Root separately authenticates all actual Source, archives/current outputs,
pins and process ownership before any exact Source/runtime grant.

Only this report was written. No imports, scripts/control reruns, tests/Cargo/
policy, Source/status changes, process/target access, artifact execution,
formatting, cleanup or commits occurred. Old31RED/all4GREEN, mutants, scoped/
HLD/product microscope, prepare/integration, F382 and all installed/schema/
Word/resource/hash49/CI/SemVer/F286/final sprint obligations remain pending.
Review ends and ownership returns to INT for distinct remediation.
