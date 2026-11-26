# F-X398 mutant controller independent audit, GLM pass 2

- Reviewer: GLM, fresh session ses_de7213973ffeu4n3m9SPrsZTjk, model dgx/GLM-5.3-Flash-EXL3, host opencode, 2026-11-26.
- Independence: this session authored none of the F398 controller, none of the F398 pure tests, none of the F398 recipes and none of the F398 product source. It also authored none of the F395 scratch work. No prior verdict is inherited and no author END is assumed.
- Mode: REVIEW. This pass wrote only this report file. No controller, test, recipe, HND, progress, plan or status change. No source edit. No git mutation, cleanup, network or process query. No import or execution of controller.py or pure_tests.py. No Cargo, target or saved executable access. No held or retired tree was touched.

## Reviewer operations, honest

This audit ran read-only metadata commands only: directory listing, `shasum -a 256`, `wc -c` and one targeted grep of the prose gate script. It then ran the explicit prose gate `python3 scripts/prose_check.py` on this report file alone. So it is not true that zero commands executed. What is true: no controller or test code was imported or executed, no product or packet executable was touched, and every command was a read-only utility or the single report prose gate.

## Custody and input basis

Packet `/Users/atulsharma/Documents/projects/tensorbee/rdocx/.claude/scratch/F-X398-mutant-controller-review-input2-20261126`, manifest SHA-256 bcb2cfbd0ec0a5f2ab601fcb8377f2a0b8974d6fe1e4e035ce722dad2740bb30, 17 members. This reviewer recomputed SHA-256 over all 16 content copies and every value matches ROOT-PROVENANCE.json and MANIFEST.json exactly, including controller.py 505bb8ecba76dc3fef1182eaac309e2c258b0e4f11ba99d1f062e48c4f4e365c at 26012 bytes and pure_tests.py 5b4a10f5bb3febe77886fdf64c501bdb9be1eed2f3cece1f023ecb516e8eda5f at 35450 bytes. RECIPES3-MANIFEST.json hashes to the admitted a1f9d54b935374b5433d3f067625e34294e84ab3aaf177211e79d26070769490. Per Root instruction the custody authentication is consumed, not reinventoried. Citations below use the frozen copies, whose originals per ROOT-PROVENANCE live in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x398-codex/.claude/scratch/F-X398-seven-mutant-controller2-20261126/`, so line numbers correspond.

The successor2 folder name differs from the REQUEST-TASK line 3 literal controller1. ROOT-PROVENANCE authenticates controller2 as the repair-generation successor of the pass 1 draft, so this is consumed lineage and not a finding.

## Runtime status, honest

The actual17case137assertion mock suite pass with zero failures, zero errors and empty stderr is Root authenticated through PURE-TEST-ACTUAL.json, whose recorded controller and test hashes equal the frozen copies, so the tested files are exactly the audited files. This audit did not rerun them. Actual7GOOD bodies, all seven mutant applications, compiles and runs and semantic classification remain pending. Every mutant is UNAPPLIED UNCOMPILED UNRUN with zero kills. Mock output proves nothing about product results. The adopted comparison source stays fbc4c90fc3aaef2a87927d0c6aca0401738283d4f6a3c8cb648e2e17e29e73ec at 1861577 bytes, confirmed against SOURCE-PINS.json, BATCH.json and CURRENT-WORKER-IDENTITY.json at Base b83aab4b. Product source was not replayed and its ended full3, affected4 and INT final reviews are consumed, not reopened.

## Adopted repair closure, verified in code

Each of the 19 adopted repairs was checked against the actual code, not against the checklist claims.

- Q1058 D1. parse_catalogue at controller.py:253-263 counts exact `selector + ": test"` lines and requires no summary. Steps 2 and 5 check exit 0 and nonzero count at controller.py:467 and controller.py:513. The selector passes to Cargo verbatim. Satisfied.
- Q1059 D2. The wrapper rebinds CTRL_DIR under the sandbox at pure_tests.py:209 and every attempt path derives from it. No fixture touches the live worker. Satisfied.
- Q1060 D3. script_sha256 guards `__file__` at controller.py:78-83 and the wrapper injects it at pure_tests.py:210. Satisfied.
- Q1061 D4. The mock is a real executable shim at pure_tests.py:190-193 and CARGO points at it, so controller argv stays structurally real. Satisfied.
- Q1062 D5. env_absence_guard fails closed at controller.py:183-190 and f4 drives the guard directly and the launcher env (pure_tests.py:231-237, 400-411). Satisfied.
- Q1063 D6. Pre-try refusals write immutable refusal records at controller.py:108-128 and 391-396, and f14 asserts on those without reading a nonexistent receipt. Satisfied.
- Q1064 D7. KeyboardInterrupt is caught at controller.py:553-555, sets interrupted and the finally still seals the receipt at controller.py:597-600. f13 proves it. Satisfied on the main path, see N1 for the narrow residual.
- Q1065 D8 plus the INT clarification. guarded_child at controller.py:334-354 joins immediately before and after every child, including each good catalogue child and the variant catalogue and body. verify_join at controller.py:266-331 persists the full expected and observed sha and byte maps, read errors and mismatches, and raises only after the record is stored. f2b and f9 prove the maps. Satisfied.
- Q1066 S1. The start guard at controller.py:431-435 is a single good-image check with third-party refusal handled in restoration. No dead variant branch. Satisfied.
- Q1067 S2. parse_catalogue has no dead loop. Satisfied.
- Q1068 S3. frozen_expected_map at controller.py:372-383 is recorded once in the receipt at controller.py:410 and never rebuilt. Satisfied.
- Q1069 S4. f10 variant LIB failure, f11 zero variant catalogue, f12 exception and f13 interrupt all exist and passed. Satisfied.
- Q1070 S5. Fixture manifests are nonempty and f6 proves member drift refuses before any child. Satisfied.
- Q1071 N1. No shutil import remains. Satisfied.
- Q1072 N2. The argv assertion at pure_tests.py:532-535 compares controller-recorded argv against the child process own log, a genuine cross-process observation, not a tautology. Satisfied.
- Q1073 N3. M7 observation at controller.py:536-550 checks the three exact strings on both stdout and stderr and records the recipe premises, with no widening and no kill credit. f16 proves the set is exactly three. Satisfied.
- Q1083 INT-D1. fresh_sandbox at pure_tests.py:101-111 creates unique exclusive retained absolute sandboxes and nothing in the file deletes. Satisfied.
- Q1084 INT-D2. load_state at controller.py:131-141 hashes MANIFEST.json against the admitted constant before any map is consumed, and every receipt records both identities at controller.py:405-406. f5 proves stale refusal. Satisfied.
- Q1087. run_cargo at controller.py:236-249 builds a globally unique `step%02d-child%03d` basename from the post-append command ordinal, writes both streams with exclusive creation and records path, bytes and sha per child. f9 proves 11 distinct stream files whose hashes match. Satisfied.

## Protocol points checked and satisfied on static reading

Stated explicitly, the following passed.

- Exact pinned absolute Cargo `/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin/cargo` with `--locked --offline --jobs 2` in every cargo argv, all pinned flags before `--` (controller.py:59, 439-442, 453-456, 486-489, 498-501, 517-520). Cargo invokes catalogue and body, never a direct binary. No extra bodies, workspace suites, rustfmt or Clippy in the controller.
- One childenv dictionary built once at controller.py:193-203 from CONFIG clear14 plus additional6, pinned PATH lead, RUST_MIN_STACK 8388608 and CARGO_TARGET_DIR /private/tmp/rdocx-s961-f398-codex-target. The same object goes to observe_env and every subprocess env. Only the private-safe projection is recorded (controller.py:206-214). The absence guard fails closed.
- Full raw stdout and stderr bytes retained per child as exclusive unique ordinal files with per-record sha and byte counts, no overwrite and no step02 collision.
- Exclusive attempt creation with reuse refusal (controller.py:357-369), no automatic retry, no next-variant fallthrough (controller.py:386-397). Receipts are exclusive-created once and chmod 444 (controller.py:100-105). Receipts carry controller version, script sha, request identity and per-command and sealed timestamps.
- Apply touches only comparison.rs, only after apply_pre_good join confirms good bytes, through an exclusive tmp and atomic replace, with whole-variant sha, bytes, new-literal uniqueness and inverse checks (controller.py:470-483, backed by load_state uniqueness and inverse checks at controller.py:156-168).
- Restoration in finally on success, failure, exception and interrupt, whole good image, verified, followed by post_restore_all13 join (controller.py:559-595). Third-party bytes preserved with explicit FAILED_RESTORATION_THIRD_PARTY_PRESERVED. f15 proves it.
- Full joins persist complete operand maps and every failed guard or prerequisite raises before dependents. Expected map frozen once.
- Kill credit is structurally zero, semantic classification stays awaiting INT, and the M7 oracle is exactly the three existing strings matching RECIPES.json M07 discriminating_assertion, observed on both channels with the actual4ADMITTED and Earlier premises recorded. A raw completed body with a failing exit is recorded as COMPLETED_RAW_RECORDED without deciding a kill.
- Owned child accounting is subprocess.run waits only. No ps, pgrep, lsof or sweep anywhere in either file.
- Fixtures stay under the authorized scratch folder in unique retained sandboxes, use a reachable executable mock with full argv, env and cwd logging, and never touch real product, packet or target. Mock launcher observations in f4 and f9 are genuine child-side records.

## Findings

### Defects

None. 0 findings.

### Smells

None. 0 findings.

### Nitpicks

### N1, an interrupt delivered inside the finally restoration window escapes without sealing the receipt

controller.py:559-595. The body catches KeyboardInterrupt at controller.py:553 and Exception at controller.py:556, but inside the finally only `except Exception` at controller.py:590 guards the restoration work. A second KeyboardInterrupt delivered while the restore read, replace or verify at controller.py:562-580 is executing propagates out of run_variant before controller.py:597-600 can seal, so the attempt directory retains its raw stream files but no RECEIPT.json and no status. Consequence: the Q1064 evidence guarantee has a narrow unsealed window, roughly the duration of one file rewrite, and the restoration verification itself is skipped. No wrong kill is possible and the primary interrupt path is sealed, so this is a residual of D7 rather than a new defect class. Recommendation: wrap the finally interior so a fresh interrupt still seals a partial receipt with an explicit restoration-unknown status. INT may accept the residual window as-is.

### N2, a stale apply tmp file wedges all later attempts at step 3

controller.py:476-478. The apply tmp name is the fixed `LIVE + ".f398variant"`, written with exclusive creation. If a crash or interrupt lands in the microsecond window between controller.py:477 and controller.py:478, that file persists, the cleanup prohibition forbids the controller from removing it, and every subsequent attempt of every variant fails at apply with FileExistsError until a human removes the stray file. The failure is honest and fail closed, and the stray `.rs.f398variant` file is not compiled, but the lane stays blocked. Recommendation: derive the tmp name from the exclusive attempt path so a stale tmp cannot outlive one attempt, or have INT authorize explicit stale-tmp removal outside the controller after a recorded failure.

### N3, seven fixtures configure the mock launcher twice and discard the first configuration

pure_tests.py:453-454, 468-469, 559-560, 578-579, 597-598, 617-618, 637-638. default_success_fixture at pure_tests.py:304-307 already calls setup_mock_launcher, then each of these fixtures immediately calls setup_mock_launcher again with the real parameters, overwriting mock_cargo.py and the shim. Consequence: the first launcher write is dead work and a reader auditing which mock configuration ran must notice the second call wins. No behavioural effect, the log path and shim are identical and every assertion passed against the effective second configuration. Recommendation: have default_success_fixture accept the launcher parameters and drop the double call.

## Categories with zero findings, explicit

- Defects: 0.
- Smells: 0.
- Product source findings: 0. Not replayed by instruction, ended reviews consumed, and the seven variant equations were independently recomputed by INT and are not reopened here.
- Drift findings: 0. All 16 copies match their authenticated hashes and the packet manifest matches the supplied bcb2cfbd value.
- Oracle widening findings: 0. The M7 string set is exactly the three existing strings and no automatic kill path exists.
- Emulated or fabricated runtime results: 0. Nothing was executed by this reviewer and no result is presented as executed.
- Unrelated or speculative-hardening findings: 0. No new framework, quota, API choice or out-of-scope work is recommended.

## Runtime and admission debt, honest

Pending regardless of this report: actual7GOOD bodies, the seven mutant applications, compiles and runs, INT semantic qualification from real future raw output, scoped acceptance and integration. The configured prerequisite text in receipts is not evidence that actual4ADMITTED or Earlier premises passed. INT admission of the exact script and the per-variant execution grants remain mandatory. Zero kills exist.

## Summary counts

- Defects: 0.
- Smells: 0.
- Nitpicks: 3 (N1 to N3).
- All 19 adopted repairs verified closed in code with citations above.
- Disposition: the three nitpicks do not block admission on their own. INT registers or waives each, then GLM remediates separately toward 0D0S0N before any live grant. No remediation was performed in this pass.

End of review pass. Control returns to Codex INT.
