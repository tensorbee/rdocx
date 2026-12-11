# F-X398 mutant controller independent pre-execution audit, GLM A pass 1

- Reviewer: GLM A, fresh session ses_de7dea971ffeYhYW2eV7ZXCXhG, host opencode, 2026-11-26.
- Independence: this session authored none of the F398 controller, none of the F398 pure tests and none of the F398 product source. It also authored none of the F395 controller, which belonged to a different retired session and is not this reviewer's work. No prior verdict is inherited. The earlier interrupted review session produced no report and is not resumed.
- Mode: REVIEW. This pass writes only this canonical report file. No source, test, fixture, scratch, HLD or formatting changes. No execution or import of the controller or the pure tests. No Cargo, target, saved binary, process, network or git mutation. Held worktrees rdocx-s961-f-x286-codex, rdocx-s961-f-x300-codex and rdocx-s954-f-x268-grok were never touched or read. The 1.8 MB F398 product implementation was not replayed.
- Custody: Root programmatically authenticated all 10 packet members and the corresponding active source files, including the identity between the frozen copies and the live worker files. This audit consumes that verification, attributes it to INT, and does not repeat the inventory. Reviewer operations in this pass were read-only metadata commands only.

## Input basis

Packet `.claude/scratch/F-X398-mutant-controller-review-input1-20261126`, manifest SHA-256 84d2e17573e2ed22eaf4b6395bae7ee354d2349e3ca431a9f5655605fb98d466. Canonical HEAD observed at 4e65759d. Citations below use the frozen copies. The live worker copies at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x398-codex/.claude/scratch/F-X398-seven-mutant-controller1-20261126/` are the byte-identical authenticated counterparts, so line numbers correspond.

## Runtime status, honest

No controller, pure-test or product source execution occurred in this audit and none is claimed. The reviewer's own operations were read-only metadata commands. Pure tests are authored and UNRUN. No mutant was applied, compiled or run. Zero kills exist. Implementation acceptance and INT admission of the exact script remain pending. Everything below is static reading of the authenticated frozen files. Source findings and runtime debt are kept distinct throughout.

## Defects

### D1, positive catalogue count is unsatisfiable under --list

controller.py:160-179 defines parse_catalogue, and its count comes only from a `test result:` summary line (controller.py:173-178). Steps 2 and 5 invoke `cargo test -p rdocx --lib ... -- <selector> --exact --list` (controller.py:309-312, 350-353). Actual libtest `--list` output prints the listed test lines such as `comparison::tests::<name>: test` and emits no `test result:` summary line at all, so count stays 0 for a genuine positive catalogue. Consequence: step 2 raises `zero good catalogue` on the first selector (controller.py:320-321) even against a perfectly healthy build, so the whole campaign is dead on arrival. It fails closed, so no wrong kill can be earned, but the protocol can never complete and REQUEST-TASK.md line 7's positive-catalogue requirement, presence with a nonzero count rather than merely exit 0, is implemented against a contract the command never produces. Recommendation: derive positivity from the exact listed `<full selector>: test` line plus exit 0 and record the raw listing, or obtain a count from a summary-bearing invocation the task actually authorizes. This must be fixed before any INT grant.

### D2, fixture harness leaks attempts into the real worker tree

pure_tests.py:180-187 rebinds WORKER, PACKET, LIVE, CARGO, TOOLCHAIN_BIN and TARGET on the exec'd module but never rebinds CTRL_DIR, which controller.py:27 computed at module exec time from the real worker path. The second wrapper repeats the same omission at pure_tests.py:280-285. Consequence: every fixture run creates attempt directories and receipts under the live worker's real controller folder, violating fixture isolation in REQUEST-TASK.md line 13, and the assertions built on `attempt_dir(sandbox, ...)` (pure_tests.py:200-209) can never observe them. Recommendation: rebind `mod["CTRL_DIR"]` in both wrappers before run_variant.

### D3, NameError on __file__ makes every exec'd fixture run crash before any receipt

controller.py:254 computes `script_sha256` with an unguarded `__file__` reference, while pure_tests.py:122 and pure_tests.py:180 execute the controller source into a fresh dict namespace that has no `__file__`. Line 23 guards the same name with `"__file__" in dir()`, so the module-level use is safe and the run_variant use is not. Consequence: run_variant raises NameError while building the receipt dict, before the try block, so no receipt is written and every fixture test that calls read_receipt crashes. Recommendation: reuse the line 23 defensive pattern at line 254, or have fixtures inject `mod["__file__"]`.

### D4, the mock cargo is unreachable from controller argv

pure_tests.py:184 and pure_tests.py:283 rebind CARGO to `fix["cargo"].split(" ")[0]`, which is sys.executable, dropping the mock script path. The controller builds all argv from the module constant CARGO alone (controller.py:295-298, 309-312, 340-343, 350-353, 364-367), there is no per-call rebuild despite the comment at pure_tests.py:184. Consequence: fixture cargo invocations run `[python3, "test", "-p", "rdocx", ...]`, which exits with an interpreter file error, the scripted lib_exit, list_stdout and body_exit outcomes never occur, and `mock_calls(log)` (pure_tests.py:208-209) raises FileNotFoundError in f5, f7 and f10 because the log is never created. Recommendation: point CARGO at a tiny executable shim whose argv0 execs the mock, so the controller argv stays structurally real.

### D5, fixture 4 is broken code and its assertion is inverted relative to the design

pure_tests.py:274-299. Line 277 calls `open(os.path.dirname(os.path.abspath(...runner...)))`, which opens a directory and raises IsADirectoryError before anything runs. The patched build_childenv (pure_tests.py:288-296) reproduces the original filter exactly (controller.py:98-107), so the injected `F398_NOT_REALLY_ABSENT` name is stripped regardless and the patch proves nothing. The check at pure_tests.py:305-308 requires `any(not v ...)` over per_name_absence, that is it requires a requested-absent name to be present, which the strip-based design makes impossible, so even a syntactically fixed runner would report failure. Consequence: the task's proof claim that environment absence failure blocks launch (REQUEST-TASK.md line 13, pure_tests.py:8) is currently backed by a test that cannot pass and would not detect a controller that failed to strip names. Recommendation: either add an explicit fail-closed absence guard to build_childenv and test that guard, or rewrite f4 to assert the truthful property, that all requested names are absent from the launcher env.

### D6, attempt reuse refusal produces no observable receipt

controller.py:220-230: exclusive_attempt raises before the try block and before any receipt exists, and run_variant reaches it at controller.py:251. pure_tests.py:415-419 then calls read_receipt on a RECEIPT.json that was never written, so f10 crashes with FileNotFoundError instead of proving refusal. Consequence: the reuse-refusal behaviour itself is real and fail closed, but the required pure-test proof (REQUEST-TASK.md line 13, receipt and attempt reuse refuses) is not delivered by a runnable assertion. Recommendation: write a small immutable refusal record for pre-try refusals, or have f10 assert on the subprocess stderr and the absence of cargo calls without reading a receipt.

### D7, an interrupt restores the source but loses the entire receipt

The finally block at controller.py:391-426 does restore the ENTIRE good image on KeyboardInterrupt, which is correct. But KeyboardInterrupt is a BaseException, is not caught by the `except Exception` at controller.py:388, and therefore propagates past controller.py:427-439, so no RECEIPT.json is sealed, no status is recorded and the `interrupted` field declared at controller.py:265 is never set. Consequence: REQUEST-TASK.md line 9 requires the interrupt path to preserve the attempt record with original timestamps and identities, and an interrupted attempt currently leaves restoration but no immutable evidence of what ran. Recommendation: catch KeyboardInterrupt explicitly around the body, set `interrupted`, and still seal the receipt.

### D8, per-child source and config joins are incomplete

REQUEST-TASK.md line 5 and the BATCH per-variant guard require full SHA, bytes and config5 joins before and after every child. The controller instead verifies at coarse phase boundaries only: preapply before step 1 (controller.py:288), after step 1 (controller.py:303), after step 2 as one block for all seven catalogue children (controller.py:322), after step 3 (controller.py:337), after step 4 (controller.py:347) and post-restore (controller.py:410). There is no join before each child, no join between the individual catalogue children inside step 2, and no join between step 5 and step 6 (controller.py:349-385). Consequence: drift to comparison.rs or a peer between two adjacent children would go unobserved, and the sole body could run against unintended bytes while the receipt still implies a clean variant state. Recommendation: wrap every cargo child so verify_all13 runs immediately before and immediately after each one, with expect good during the good phase and expect_variant from step 3 onward, recording each join in the receipt as its own phase entry.

## Smells

### S1, unreachable variant branch in the start guard

controller.py:280-287 first admits the chosen known variant image as an allowed pre-state and then immediately refuses anything that is not the good image, making the first branch dead and the comment about a bounded continuation misleading. Consequence: a reader may believe a start-from-variant mode exists when it never does. Recommendation: collapse to a single good-image check with the third-party refusal message retained.

### S2, dead loop in parse_catalogue

controller.py:169-171 iterates lines and does nothing. Consequence: noise around the parsing contract that D1 already shows is wrong. Recommendation: delete with the D1 fix.

### S3, expected map built then discarded

controller.py:290-291 builds a per-selector expected map and deletes it on the next line. Consequence: suggests a discarded expected-map comparison, and the mid-attempt expected map that the task says must never change does not actually exist in recorded form. Recommendation: delete the dead pair or keep the map in the receipt as the frozen expectation.

### S4, fixture coverage misses the variant-phase failure paths

pure_tests.py:312-333 cover good-phase compile failure and good-phase zero catalogue only. The variant fresh LIB compile failure (controller.py:345-346) and the zero variant catalogue (controller.py:360-361) are never exercised, and no interrupt-restore fixture exists despite D7. Consequence: the fail-closed behaviour on the variant half of the protocol, which is where real mutants run, is unproven. Recommendation: add fixtures driving lib_exit and zero list output at steps 4 and 5.

### S5, packet authentication is vacuous in fixtures

pure_tests.py:83 writes MANIFEST.json with an empty members list, so load_state's member authentication loop (controller.py:64-70) never rejects anything in any fixture. Consequence: the packet drift guard, which is the controller's first defence against auditing a moving target, has no test. Recommendation: add a fixture with one tampered member and expect a stop before any cargo call.

## Nitpicks

### N1, unused import

pure_tests.py:22 imports shutil and never uses it.

### N2, tautological argv assertion

controller.py:300, 314 compare `receipt["commands"][-1]["argv"]` to the very object just stored, which can never fail. Harmless, but it is a mock-count-shaped tautology of the kind the task warns about.

### N3, M7 oracle observation reads stdout only

controller.py:380-384 searches the three exact strings in stdout only, while libtest failure text can land on stderr under some configurations. Informational only, since no kill credit is granted here, and the string set correctly stays the exact three from RECIPES.json M07 with no widening (controller.py:36-40).

## Protocol points checked and satisfied

Stated explicitly, the following audit points passed on static reading. Exact pinned absolute cargo with `--locked --offline --jobs 2` present in every cargo argv (controller.py:33, 295-298, 309-312, 340-343, 350-353, 364-367). All pinned flags precede `--`. One childenv dictionary built once and passed to every subprocess (controller.py:98-107, 122-128), with the projection-only observation recorded (controller.py:110-119). Full raw stdout and stderr bytes retained as files with sha and byte counts (controller.py:148-156). Exact controller version, script sha and request identity in each receipt (controller.py:252-256). Exclusive new attempt path with reuse refusal (controller.py:220-230), no automatic retry and no next-variant fallthrough (controller.py:241-249). Apply verifies the whole variant sha and bytes plus inverse uniqueness (controller.py:78-82, 324-337). Known-source-only overwrite in restoration with third-party preservation and explicit failed status (controller.py:391-425). Owned child waiting via subprocess.run only, no ps, pgrep or lsof anywhere in the two files. Zero automatic kill credit, semantic classification stays awaiting INT (controller.py:262-263, 385). M7 records only the three exact existing strings, no oracle widening (controller.py:36-40, 380-384). M07 recipe respects the ONLY-three-strings rule and the all4ADMITTED and Earlier prerequisites wording (RECIPES.json:250-289). All seven selectors in BATCH.json match the seven recipe selectors exactly. SOURCE-PINS carries exactly 13 members and CONFIG5-INDEX exactly 5, matching the all13 and config5 joins in verify_all13 (controller.py:182-217).

## Categories with zero findings

- Product source findings: 0. The 1.8 MB comparison.rs implementation was not replayed by instruction and has ended full3, affected4 and INT final source reviews. This is a scope statement, not a tested claim about that source.
- Emulated or fabricated runtime results: 0. Nothing in the proposed artifacts was executed by this reviewer and no result is presented as executed.
- Drift findings: 0. Root's custody authentication covers all packet members and both active worker files, and this audit consumes it.

## Summary counts

- Defects: 8 (D1 to D8).
- Smells: 5 (S1 to S5).
- Nitpicks: 3 (N1 to N3).
- Findings: 16 total. All 16 block INT acceptance of the proposed draft under the user0D0S0N disposition. D1 is the most structural, since it makes the step 2 catalogue contract unsatisfiable, and D2 to D6 block the pure-test phase from ever going green. D7 and D8 are record-integrity and join-coverage gaps. Root will register and assign fixes, no remediation was performed in this pass.

## Pending after this audit regardless of findings

Pure tests remain authored and UNRUN. No mutant application, compile or run has occurred and zero kills exist. INT admission of the exact controller script and the per-variant execution grants remain pending. No feature status, completion or dependency credit is granted by this report.

End of review pass. Control returns to Codex INT.
