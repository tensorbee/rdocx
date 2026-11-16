# F-X377 contract review pass 1

**Mode**: independent design contract review, read-only
**Verdict**: 1 defect, 0 smells, 0 nitpicks
**Recommendation**: revise the launch/interruption ordering before approval

Reviewed the sole draft `.claude/plans/F-X377-design.md`, SHA256 `420ce9e9e5a1563a1fef6e468ad26ec83b5b0495d11751ad80eeb13010d5e174`, against AGENTS, CLAUDE, WORKFLOW acceptance contracts, canonical design and microscope rules, the generated design adapter, risk routing, F377 registration, HLD15 finite supervision, existing helper and policy-test seams, and the actual later ps observation and both frozen failed observer leases. I did not author this plan. No source, evidence, plan or status was modified. No probe, observer, test, Cargo, policy suite or cleanup was executed.

## Defect

### D1, Make TERM deferral active before Popen, rather than an operation after launch

**Citation**: `.claude/plans/F-X377-design.md:34` and `.claude/plans/F-X377-design.md:35`.

The numbered launch protocol first launches, retains and persists the child in step2, then says to capture parent TERM in step3. It mentions the existing deferral discipline, but does not explicitly require installing that handler before Popen or enclosing the launch-to-registration interval in the actual finally-wait scope. Following the stated order leaves a stop delivered after the separate observer session starts but before step3 subject to the previous parent handler. That handler may terminate or interrupt the controller before the actual child object, PID receipt and finally-wait ownership are secured. The observer cannot be recovered through workload-group cleanup because the design deliberately places it in another session.

The existing mechanism cited as precedent installs its deferring handler before Popen at `scripts/sprint_workflow.py:4745`, launches at `:4749`, persists actual launch facts at `:4751-4752`, then honors a captured stop at `:4753-4755`, all inside the try/finally that begins at `:4742` and `:4770`. This is essential launch ordering, rather than a generic later cleanup instruction.

Revise the plan to state this ordering explicitly: inspect the original mask and install parent deferral before Popen, keep TERM unblocked in the child, enter the finally-wait scope before launch, retain the returned actual Popen/PID in memory before a pending stop can raise, persist or record its failure, and only then honor the pending stop. Retain the existing no-signal and first-error rules. Extend C5's controlled cases to invoke the installed handler from the Popen provider immediately before returning the child and from the first postlaunch persistence boundary. Both must show the real child reaches finally wait, actual launch facts are retained, no observer signal occurs, and handler/mask restoration and first-error priority hold. This is a bounded clarification of the selected mechanism, with no new framework or helper needed.

## Smells

0 smells. The selected canonical executable example plus existing test-method extension is a practical bounded surface for two private controller consumers. It avoids changing the workload helper, adding a shipping module or introducing a controller framework. Its fixed command, actual receipts, bounded interpretation, caller-owned unreaped-object registry and separate snapshot/idle/lock responsibilities are concrete.

## Nitpicks

0 nitpicks.

## Evidence and acceptance assessment

The later read-only observation hashes to `b4e02f9c262f459e9967242bf67e135de0ca8c760a15fd838b95a6ed7530ab40` and records actual launcher UID/EUID501, child self-row EUID0/RUID501, actual wait0 and no signals. The original F353 lease hashes to `9774ef4a76249c0d82e274cf00f000efbcebe27ef2d748889e4476b754e3e289`. The original F362 lease hashes to `03ebaca48fda3219a6cd78d8c2517c9807205e5422dc882d00ac22cb07d60c36`. Both retain actual wait, exit1, reaped/group-gone flags, unsafe lease and no signals, and neither contains the rejected identity tuple. The plan correctly does not reconstruct either original tuple or invent a race.

The effective-UID ownership guard remains correct for signal-authorized workload children. The proposed snapshot makes no identity lease or signal authority, checks finite authenticated PID and PGID membership conservatively, and keeps self-row absence unknown. Five-second initial wait plus20-second final allowance, oversized or malformed output, persistence/close/restoration failures, actual first exception preservation and the live unreaped-object registry are explicitly distinguished from observation success. A valid snapshot does not establish target idle, lock release, complete descendant cleanup or successful earlier waits.

A377-1 through A377-6 map the registered story without product/API/XML/performance expansion. Controlled fault sensitivity, actual source-bound Darwin evidence, byte-exact unchanged helper and frozen failures, policy256tests/2skips, generated-adapter drift, independent implementation review and future controller-specific assessment remain due. No historical runtime batch becomes GREEN or needs replay merely to demonstrate this observer fix. Contract approval remains pending D1 and INT's explicit standing-ruling adoption of Q-S961-INT-113.
